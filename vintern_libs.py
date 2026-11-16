"""Thư viện của Vintern (PyTorch, transformers...) – tải về khi người dùng bấm «Tải Vintern» trong app.

Bộ cài không kèm các thư viện này cho nhẹ (~70 MB nén). Danh sách wheel cần tải (tên, URL, sha256,
dung lượng) do installer/build_installer.py tạo từ đúng các phiên bản đang chạy ổn trên máy đóng gói,
lưu ở vintern_wheels.json. Không cần pip: tải từng wheel, kiểm sha256, giải nén vào vintern_libs/.

Khi chạy từ mã nguồn (.venv đã có sẵn torch...) module này không làm gì.
"""
from __future__ import annotations

import fnmatch
import hashlib
import importlib
import json
import shutil
import sys
import time
import zipfile
from pathlib import Path
from typing import Callable, Optional

BASE_DIR = Path(__file__).parent
MANIFEST = BASE_DIR / "vintern_wheels.json"
LIBS_DIR = BASE_DIR / "vintern_libs"
TMP_DIR = BASE_DIR / "vintern_libs.tmp"
WHEEL_DIR = TMP_DIR / "wheels"
MARKER = LIBS_DIR / "DA_CAI_XONG.json"

# File trong wheel không cần lúc chạy (giống PACKAGE_SKIP của bộ cài): bỏ đi đỡ ~800 MB ổ đĩa
SKIP = [
    "torch/lib/*.lib", "torch/include/*", "torch/share/*", "torch/bin/*",
    "*/tests/*", "*/test/*", "*.pyi", "*.pyc", "*/__pycache__/*",
]


def manifest() -> Optional[dict]:
    try:
        return json.loads(MANIFEST.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def installed() -> bool:
    return MARKER.is_file()


def activate() -> None:
    """Thêm vintern_libs/ vào sys.path (sau site-packages) nếu đã cài xong."""
    if installed() and str(LIBS_DIR) not in sys.path:
        sys.path.append(str(LIBS_DIR))
        importlib.invalidate_caches()


def total_bytes() -> int:
    m = manifest()
    return sum(w["size"] for w in m["wheels"]) if m else 0


def downloaded_bytes() -> int:
    """Dung lượng wheel đã tải (cả file .part đang tải dở)."""
    if installed():
        return total_bytes()
    if not WHEEL_DIR.is_dir():
        return 0
    total = 0
    for f in WHEEL_DIR.iterdir():
        try:
            total += f.stat().st_size
        except OSError:
            pass
    return total


def _sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _download(wheel: dict, log: Callable[[str], None]) -> Path:
    """Tải 1 wheel (tải tiếp nếu có .part), kiểm sha256."""
    import urllib.error
    import urllib.request

    from tesseract_engine import _ssl_context

    dest = WHEEL_DIR / wheel["filename"]
    if dest.is_file() and dest.stat().st_size == wheel["size"]:
        return dest
    part = dest.with_name(dest.name + ".part")
    opener = urllib.request.build_opener(urllib.request.HTTPSHandler(context=_ssl_context()))
    for attempt in range(1, 4):
        have = part.stat().st_size if part.is_file() else 0
        if have >= wheel["size"]:
            break
        req = urllib.request.Request(wheel["url"], headers={"User-Agent": "ocr-tieng-viet"})
        if have:
            req.add_header("Range", f"bytes={have}-")
        try:
            with opener.open(req, timeout=60) as resp:
                mode = "ab" if have and resp.status == 206 else "wb"
                with open(part, mode) as f:
                    shutil.copyfileobj(resp, f, 1 << 20)
            break
        except (urllib.error.URLError, OSError) as exc:
            if attempt == 3:
                raise
            log(f"  loi mang ({exc}) - thu lai lan {attempt + 1}...")
            time.sleep(3 * attempt)
    if _sha256(part) != wheel["sha256"]:
        part.unlink()
        raise RuntimeError(f"File {wheel['filename']} tai ve bi hong (sai sha256) - hay tai lai.")
    part.replace(dest)
    return dest


def _extract(wheel_path: Path, site: Path) -> None:
    with zipfile.ZipFile(wheel_path) as zf:
        for info in zf.infolist():
            name = info.filename
            if info.is_dir() or name.startswith("/") or ".." in Path(name).parts:
                continue
            parts = name.split("/")
            if parts[0].endswith(".data"):  # <goi>.data/purelib|platlib/... -> site-packages; bỏ scripts, headers
                if len(parts) < 3 or parts[1] not in ("purelib", "platlib"):
                    continue
                name = "/".join(parts[2:])
            if any(fnmatch.fnmatch(name, pat) for pat in SKIP):
                continue
            target = site / name
            target.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(info) as src, open(target, "wb") as dst:
                shutil.copyfileobj(src, dst, 1 << 20)


MAX_PATH = 259   # giới hạn đường dẫn đầy đủ của Windows (không bật "long paths"): 260 gồm ký tự kết thúc


def check_path_length(m: Optional[dict] = None) -> None:
    """File dài nhất trong thư viện Vintern (numpy.libs\\libopenblas64__...dll ~110 ký tự) mà đặt vào thư mục
    quá sâu thì Windows không giải nén/nạp được. Báo trước kèm cách xử lý. 'max_rel' do build ghi vào manifest."""
    m = m or manifest() or {}
    longest = len(str(LIBS_DIR)) + 1 + int(m.get("max_rel", 120))
    if longest > MAX_PATH:
        raise RuntimeError(
            f"Thu muc app qua sau ({longest} ky tu, Windows chi cho {MAX_PATH}). Hay chep ca thu muc OCR-TiengViet "
            f"ra gan o dia (vd D:\\OCR-TiengViet hoac C:\\OCR-TiengViet) roi bam Tai Vintern lai."
        )


def install(log: Callable[[str], None] = print) -> Path:
    """Tải + giải nén toàn bộ wheel trong manifest vào vintern_libs/. Chạy lại được nếu bị ngắt."""
    m = manifest()
    if m is None:
        raise RuntimeError("Thieu vintern_wheels.json - ban cai nay khong tai duoc thu vien Vintern.")
    if installed():
        return LIBS_DIR
    check_path_length(m)   # trước khi tải: thư mục quá sâu thì báo ngay, đỡ tải 240 MB rồi mới lỗi
    WHEEL_DIR.mkdir(parents=True, exist_ok=True)
    wheels = m["wheels"]
    log(f"Tai {len(wheels)} goi thu vien ({total_bytes() / 1048576:.0f} MB)...")
    paths = []
    for i, w in enumerate(sorted(wheels, key=lambda w: -w["size"]), 1):
        log(f"  [{i}/{len(wheels)}] {w['filename']} ({w['size'] / 1048576:.1f} MB)")
        paths.append(_download(w, log))
    log("Giai nen thu vien...")
    # Giải nén thẳng vào vintern_libs (không qua thư mục tạm, để đường dẫn ngắn). File đánh dấu ghi SAU CÙNG:
    # bị ngắt giữa chừng thì chưa có file này, lần sau giải nén lại từ đầu.
    shutil.rmtree(LIBS_DIR, ignore_errors=True)
    LIBS_DIR.mkdir(parents=True)
    for p in paths:
        _extract(p, LIBS_DIR)
    MARKER.write_text(json.dumps(
        {"python": m.get("python"), "wheels": [w["filename"] for w in wheels]}, indent=1), encoding="utf-8")
    shutil.rmtree(TMP_DIR, ignore_errors=True)
    log(f"Da cai thu vien Vintern vao {LIBS_DIR}")
    return LIBS_DIR
