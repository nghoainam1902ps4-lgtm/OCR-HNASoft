"""Bộ đọc thứ hai VietOCR (vgg_transformer) cho việc gán nhãn bằng đồng thuận — CHỈ dùng trong finetune, app không cần.

Cài (ngoài môi trường app):  .venv/Scripts/python.exe -m pip install --target finetune/vietocr_libs --no-deps vietocr einops
rồi đặt vào finetune/vietocr_libs: vgg_transformer.yml (Cfg.load_config_from_name('vgg_transformer').save) và
vgg_transformer.pth (https://vocr.vn/data/vietocr/vgg_transformer.pth). Trọng số nạp với weights_only=True.
"""
import sys
from pathlib import Path

LIBS = Path(__file__).resolve().parent / "vietocr_libs"
sys.path.insert(0, str(LIBS))

import torch  # noqa: E402
from PIL import Image  # noqa: E402
from vietocr.tool.config import Cfg  # noqa: E402
from vietocr.tool.translate import build_model, process_input, translate  # noqa: E402


class Reader:
    def __init__(self, threads: int = 6):
        torch.set_num_threads(threads)
        cfg = Cfg.load_config_from_file(str(LIBS / "vgg_transformer.yml"))
        cfg["device"] = "cpu"
        cfg["cnn"]["pretrained"] = False
        self.cfg = cfg
        self.model, self.vocab = build_model(cfg)
        state = torch.load(str(LIBS / "vgg_transformer.pth"), map_location="cpu", weights_only=True)
        self.model.load_state_dict(state)
        self.model.eval()

    @torch.inference_mode()
    def read(self, images: list[Image.Image], batch: int = 16) -> list[str]:
        out = []
        c = self.cfg["dataset"]
        for i in range(0, len(images), batch):
            group = images[i:i + batch]
            for img in group:      # ảnh dòng khác bề rộng: đọc từng ảnh (đủ nhanh trên CPU)
                x = process_input(img.convert("RGB"), c["image_height"], c["image_min_width"], c["image_max_width"])
                s = translate(x, self.model)[0].tolist()
                out.append(self.vocab.decode(s[0]) if isinstance(s[0], list) else self.vocab.decode(s))
        return out
