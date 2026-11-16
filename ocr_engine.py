"""Nạp model Vintern-1B-v3_5 và chạy OCR trên CPU."""
from __future__ import annotations

import os
import threading
import time
from pathlib import Path
from typing import Callable, Optional

import torch
import torchvision.transforms as T
from PIL import Image
from torchvision.transforms.functional import InterpolationMode
from transformers import AutoModel, AutoTokenizer, StoppingCriteria, StoppingCriteriaList

MODEL_DIR = Path(__file__).parent / "models" / "Vintern-1B-v3_5"
DEFAULT_PROMPT = (
    "Hãy chép lại chính xác toàn bộ văn bản có trong ảnh theo đúng thứ tự từ trên xuống dưới, "
    "giữ nguyên từng dòng, không tóm tắt, không thêm bớt."
)

IMAGENET_MEAN = (0.485, 0.456, 0.406)
IMAGENET_STD = (0.229, 0.224, 0.225)
IMAGE_SIZE = 448


def _build_transform(input_size: int):
    return T.Compose([
        T.Lambda(lambda img: img.convert("RGB") if img.mode != "RGB" else img),
        T.Resize((input_size, input_size), interpolation=InterpolationMode.BICUBIC),
        T.ToTensor(),
        T.Normalize(mean=IMAGENET_MEAN, std=IMAGENET_STD),
    ])


def _find_closest_aspect_ratio(aspect_ratio, target_ratios, width, height, image_size):
    best_ratio_diff = float("inf")
    best_ratio = (1, 1)
    area = width * height
    for ratio in target_ratios:
        target_aspect_ratio = ratio[0] / ratio[1]
        ratio_diff = abs(aspect_ratio - target_aspect_ratio)
        if ratio_diff < best_ratio_diff:
            best_ratio_diff = ratio_diff
            best_ratio = ratio
        elif ratio_diff == best_ratio_diff:
            if area > 0.5 * image_size * image_size * ratio[0] * ratio[1]:
                best_ratio = ratio
    return best_ratio


def _dynamic_preprocess(image, min_num=1, max_num=12, image_size=448, use_thumbnail=False):
    """Cắt ảnh thành các ô 448x448 theo tỉ lệ khung hình (giống code gốc của model)."""
    orig_width, orig_height = image.size
    aspect_ratio = orig_width / orig_height
    target_ratios = set(
        (i, j)
        for n in range(min_num, max_num + 1)
        for i in range(1, n + 1)
        for j in range(1, n + 1)
        if min_num <= i * j <= max_num
    )
    target_ratios = sorted(target_ratios, key=lambda x: x[0] * x[1])
    ratio = _find_closest_aspect_ratio(aspect_ratio, target_ratios, orig_width, orig_height, image_size)
    target_width = image_size * ratio[0]
    target_height = image_size * ratio[1]
    blocks = ratio[0] * ratio[1]

    resized_img = image.resize((target_width, target_height), Image.BICUBIC)
    processed = []
    cols = target_width // image_size
    for i in range(blocks):
        box = (
            (i % cols) * image_size,
            (i // cols) * image_size,
            ((i % cols) + 1) * image_size,
            ((i // cols) + 1) * image_size,
        )
        processed.append(resized_img.crop(box))
    if use_thumbnail and len(processed) != 1:
        processed.append(image.resize((image_size, image_size), Image.BICUBIC))
    return processed


def image_to_pixel_values(image: Image.Image, max_num: int = 6) -> torch.Tensor:
    image = image.convert("RGB")
    transform = _build_transform(IMAGE_SIZE)
    tiles = _dynamic_preprocess(image, image_size=IMAGE_SIZE, use_thumbnail=True, max_num=max_num)
    return torch.stack([transform(t) for t in tiles])


class _ProgressCriteria(StoppingCriteria):
    """Được gọi sau mỗi token sinh ra: báo tiến độ và cho phép dừng giữa chừng."""

    def __init__(self, tokenizer, on_progress, should_cancel, every: int = 6):
        self.tokenizer = tokenizer
        self.on_progress = on_progress
        self.should_cancel = should_cancel
        self.every = every
        self.steps = 0

    def __call__(self, input_ids, scores, **kwargs):
        self.steps += 1
        if self.on_progress and (self.steps % self.every == 0 or self.steps == 1):
            try:
                partial = self.tokenizer.decode(input_ids[0], skip_special_tokens=True)
            except Exception:
                partial = ""
            self.on_progress(self.steps, partial)
        stop = bool(self.should_cancel and self.should_cancel())
        return torch.full((input_ids.shape[0],), stop, dtype=torch.bool, device=input_ids.device)


class Engine:
    def __init__(self):
        self.state = "idle"  # idle | loading | ready | error
        self.error: Optional[str] = None
        self.load_seconds = 0.0
        self.model = None
        self.tokenizer = None
        self.threads = max(1, (os.cpu_count() or 2) // 2)
        self._lock = threading.Lock()

    def load(self):
        with self._lock:
            if self.state == "ready":
                return
            self.state = "loading"
            self.error = None
            t0 = time.time()
            try:
                if not (MODEL_DIR / "model.safetensors").exists():
                    raise FileNotFoundError(
                        f"Chưa có model tại {MODEL_DIR}. Hãy chạy download_model.py trước."
                    )
                from download_model import patch_auto_map

                patch_auto_map(MODEL_DIR)  # nạp mã nguồn model từ thư mục cục bộ, không cần mạng
                torch.set_num_threads(self.threads)
                self.tokenizer = AutoTokenizer.from_pretrained(
                    str(MODEL_DIR), trust_remote_code=True, use_fast=False
                )
                self.tokenizer.model_max_length = 100_000  # ảnh nhiều ô => chuỗi dài, tránh cảnh báo
                self.model = AutoModel.from_pretrained(
                    str(MODEL_DIR),
                    torch_dtype=torch.float32,  # CPU: float32 nhanh và ổn định hơn bfloat16
                    low_cpu_mem_usage=True,
                    trust_remote_code=True,
                    use_flash_attn=False,
                ).eval()
                self.load_seconds = time.time() - t0
                self.state = "ready"
            except Exception as exc:  # noqa: BLE001
                self.error = f"{type(exc).__name__}: {exc}"
                self.state = "error"
                raise

    @torch.inference_mode()
    def ocr(
        self,
        image: Image.Image,
        prompt: str = DEFAULT_PROMPT,
        max_num: int = 6,
        num_beams: int = 1,
        max_new_tokens: int = 2048,
        repetition_penalty: float = 1.1,
        on_progress: Optional[Callable[[int, str], None]] = None,
        should_cancel: Optional[Callable[[], bool]] = None,
    ) -> tuple[str, int]:
        """Trả về (văn bản, số token đã sinh)."""
        if self.state != "ready":
            self.load()
        pixel_values = image_to_pixel_values(image, max_num=max_num).to(torch.float32)
        criteria = _ProgressCriteria(self.tokenizer, on_progress, should_cancel)
        generation_config = dict(
            max_new_tokens=int(max_new_tokens),
            do_sample=False,
            num_beams=int(num_beams),
            repetition_penalty=float(repetition_penalty),
            pad_token_id=self.tokenizer.pad_token_id or self.tokenizer.eos_token_id,
            stopping_criteria=StoppingCriteriaList([criteria]),
        )
        question = prompt if "<image>" in prompt else "<image>\n" + prompt
        response = self.model.chat(self.tokenizer, pixel_values, question, generation_config)
        return response.strip(), criteria.steps


engine = Engine()
