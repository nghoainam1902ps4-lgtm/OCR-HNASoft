"""Tải model về thư mục models/.

    python download_model.py                  tải những model mà bản cài này dùng được
    python download_model.py vintern          chỉ tải Vintern-1B-v3_5 (3,5 GB)
    python download_model.py tesseract        chỉ tải dữ liệu tiếng Việt cho Tesseract (12 MB)
    python download_model.py vintern tesseract --pause-on-error

Tải dở có thể chạy lại, phần đã tải được giữ nguyên.
"""
import importlib.util
import json
import sys
from pathlib import Path

import vintern_libs

vintern_libs.activate()  # thư viện Vintern tải về sau khi cài nằm ở vintern_libs/

MODEL_ID = "5CD-AI/Vintern-1B-v3_5"
MODEL_DIR = Path(__file__).parent / "models" / "Vintern-1B-v3_5"


def patch_auto_map(model_dir: Path = MODEL_DIR) -> bool:
    """Sửa auto_map trong config.json để nạp mã nguồn model từ thư mục cục bộ
    (không cần gọi lên Hugging Face mỗi lần mở app). Trả về True nếu có sửa."""
    cfg_path = model_dir / "config.json"
    if not cfg_path.exists():
        return False
    cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
    auto_map = cfg.get("auto_map") or {}
    changed = False
    for key, value in list(auto_map.items()):
        if isinstance(value, str) and "--" in value:
            auto_map[key] = value.split("--", 1)[1]
            changed = True
    if changed:
        cfg_path.write_text(json.dumps(cfg, indent=2, ensure_ascii=False), encoding="utf-8")
    return changed


def vintern_libs_installed() -> bool:
    """Bản cài mới không kèm torch/transformers; chạy từ mã nguồn thì .venv đã có sẵn."""
    return all(importlib.util.find_spec(m) for m in ("torch", "transformers", "huggingface_hub"))


VINTERN_FILES = [
    "config.json", "generation_config.json", "model.safetensors",
    "tokenizer_config.json", "special_tokens_map.json", "added_tokens.json", "vocab.json", "merges.txt",
    "configuration_intern_vit.py", "configuration_internvl_chat.py", "conversation.py",
    "modeling_intern_vit.py", "modeling_internvl_chat.py",
]
VINTERN_WEIGHTS_MIN = 3_700_000_000  # model.safetensors ~3,75 GB; nhỏ hơn là file chép/tải dở


def vintern_complete(model_dir: Path = MODEL_DIR) -> bool:
    """Đủ file để chạy offline (đã tải xong lần trước)."""
    weights = model_dir / "model.safetensors"
    return (
        all((model_dir / f).is_file() for f in VINTERN_FILES)
        and weights.stat().st_size >= VINTERN_WEIGHTS_MIN
    )


def download_vintern() -> Path:
    if not vintern_libs_installed():  # bước 1: thư viện PyTorch, transformers... (~240 MB)
        vintern_libs.install()
        vintern_libs.activate()
        if not vintern_libs_installed():
            raise RuntimeError("Da cai thu vien Vintern nhung khong nap duoc torch/transformers.")
    if vintern_complete():  # đã có đủ model thì không cần mạng
        patch_auto_map()
        return MODEL_DIR
    from huggingface_hub import snapshot_download

    MODEL_DIR.mkdir(parents=True, exist_ok=True)
    snapshot_download(
        repo_id=MODEL_ID,
        local_dir=str(MODEL_DIR),
        allow_patterns=["*.json", "*.py", "*.txt", "*.safetensors"],
    )
    if not (MODEL_DIR / "model.safetensors").is_file():
        raise RuntimeError("Tai xong nhung khong thay model.safetensors.")
    patch_auto_map()
    return MODEL_DIR


def download_tesseract() -> Path:
    import tesseract_engine

    if tesseract_engine.find_tesseract() is None:
        raise RuntimeError(
            "Ban cai nay khong kem Tesseract. Chay lai file cai dat va chon them Tesseract."
        )
    return tesseract_engine.download_tessdata()


TASKS = {
    "vintern": ("Vintern-1B-v3_5 (thu vien ~240 MB + model 3,5 GB)", download_vintern),
    "tesseract": ("du lieu tieng Viet tessdata_best cho Tesseract (12 MB)", download_tesseract),
}


def _default_names() -> list:
    """Không chỉ định thì tải cho những model mà bản cài này có sẵn phần chạy."""
    import tesseract_engine

    names = []
    if vintern_libs_installed() or vintern_libs.manifest() is not None:
        names.append("vintern")
    if tesseract_engine.find_tesseract() is not None:
        names.append("tesseract")
    return names


def main(argv: list) -> int:
    pause_on_error = "--pause-on-error" in argv
    names = [a.lower() for a in argv if not a.startswith("--")]
    unknown = [n for n in names if n not in TASKS]
    if unknown:
        print("Khong co model:", ", ".join(unknown), "- chi nhan: vintern, tesseract")
        return 2
    names = names or _default_names()
    if not names:
        print("Ban cai nay khong co model nao de tai.")
    failed = []
    for name in names:
        label, func = TASKS[name]
        print(f"\n=== {label}: kiem tra, thieu thi tai ===", flush=True)
        try:
            print("Xong:", func(), flush=True)
        except KeyboardInterrupt:
            print("\nDa dung theo yeu cau.")
            failed.append(name)
            break
        except Exception as exc:  # noqa: BLE001
            print(f"LOI khi tai {name}: {type(exc).__name__}: {exc}", flush=True)
            failed.append(name)
    if failed:
        print(
            "\nChua tai duoc:", ", ".join(failed),
            "\nKiem tra ket noi mang roi chay lai (phan da tai duoc giu nguyen).",
        )
        if pause_on_error:
            try:
                input("Nhan Enter de dong cua so nay...")
            except EOFError:
                pass
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
