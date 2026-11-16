"""OCR bằng Tesseract 5 với dữ liệu tiếng Việt tessdata_best (gọi tesseract.exe)."""
from __future__ import annotations

import io
import os
import re
import shutil
import subprocess
from pathlib import Path
from typing import Optional

from PIL import Image

BASE_DIR = Path(__file__).parent
TESSDATA_DIR = BASE_DIR / "models" / "tessdata_best"
LANG = "vie"
TESSDATA_URL = "https://github.com/tesseract-ocr/tessdata_best/raw/main/vie.traineddata"

# Chế độ phân tích bố cục trang (--psm) đưa ra giao diện
PSM_MODES = {3: "Tự động", 4: "Một cột", 6: "Một khối văn bản", 11: "Chữ rải rác"}


def find_tesseract() -> Optional[Path]:
    candidates = [
        os.environ.get("TESSERACT_EXE"),
        BASE_DIR / "tools" / "tesseract" / "tesseract.exe",
        Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Tesseract-OCR" / "tesseract.exe",
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Tesseract-OCR" / "tesseract.exe",
        shutil.which("tesseract"),
    ]
    for c in candidates:
        if c and Path(c).is_file():
            return Path(c)
    return None


AGRI_LANG = "vie_agri"   # fine-tune cho văn bản Agribank – mặc định khi có
LANG_LABELS = {LANG: "bản gốc (tessdata_best)", AGRI_LANG: "Văn bản Agribank"}


def lang_label(lang: str) -> str:
    return LANG_LABELS.get(lang, "đã fine-tune")


def list_langs() -> list[str]:
    """Các model có trong models/tessdata_best: vie_agri, vie trước, rồi các bản fine-tune khác."""
    if not TESSDATA_DIR.is_dir():
        return []
    names = sorted(p.stem for p in TESSDATA_DIR.glob("*.traineddata") if not p.stem.startswith("kiemtra_"))
    order = [AGRI_LANG, LANG]
    return sorted(names, key=lambda n: (order.index(n) if n in order else len(order), n))


def default_lang() -> str:
    return AGRI_LANG if (TESSDATA_DIR / f"{AGRI_LANG}.traineddata").is_file() else LANG


def lang_updated(lang: str) -> Optional[float]:
    """Thời điểm (mtime) của file .traineddata – với vie_agri là lúc xuất bản fine-tune đang dùng."""
    path = TESSDATA_DIR / f"{lang}.traineddata"
    return path.stat().st_mtime if path.is_file() else None


def replace_lang(lang: str, data: bytes, source_mtime: Optional[float] = None) -> Path:
    """Thay models/tessdata_best/<lang>.traineddata bằng file mới sau khi chạy thử được với Tesseract.
    Bản cũ giữ lại thành <lang>.traineddata.bak (không hiện trong danh sách model)."""
    import time
    import uuid

    if len(data) < 1_000_000:
        raise ValueError("File quá nhỏ, không phải dữ liệu huấn luyện Tesseract (.traineddata ~12 MB).")
    TESSDATA_DIR.mkdir(parents=True, exist_ok=True)
    test_name = f"kiemtra_{uuid.uuid4().hex[:8]}"
    test_path = TESSDATA_DIR / f"{test_name}.traineddata"
    test_path.write_bytes(data)
    try:
        probe = Image.new("RGB", (400, 60), "white")
        from PIL import ImageDraw

        ImageDraw.Draw(probe).text((10, 20), "Agribank 2026", fill="black")
        try:
            ocr(probe, psm=7, lang=test_name)
        except RuntimeError as exc:
            raise ValueError("Tesseract không đọc được file này – không phải file .traineddata hợp lệ "
                             "(hoặc file bị hỏng khi chép).") from exc
        dest = TESSDATA_DIR / f"{lang}.traineddata"
        if dest.is_file():
            shutil.copy2(dest, dest.with_name(dest.name + ".bak"))
        for attempt in range(5):  # tác vụ OCR đang dùng file thì Windows chưa cho thay – chờ chút
            try:
                os.replace(test_path, dest)
                break
            except PermissionError:
                if attempt == 4:
                    raise ValueError("File đang được dùng (có tác vụ OCR đang chạy). Đợi xong rồi thử lại.")
                time.sleep(1)
        if source_mtime:
            os.utime(dest, (time.time(), source_mtime))
        return dest
    finally:
        test_path.unlink(missing_ok=True)


def availability() -> tuple[bool, str]:
    """(dùng được hay không, lý do nếu không)."""
    if find_tesseract() is None:
        return False, "Bản cài này không kèm Tesseract. Chạy lại file cài đặt và chọn thêm Tesseract (hoặc xem README.md)."
    if not (TESSDATA_DIR / f"{LANG}.traineddata").is_file():
        return False, (
            f"Chưa tải dữ liệu tiếng Việt ({LANG}.traineddata, 12 MB). Chạy tai_model.bat trong thư mục app "
            "(hoặc mục «Tải model» trong Start menu)."
        )
    return True, ""


# Dòng mở đầu một mục mới (gạch đầu dòng, "1.", "a)", "II.", "Điều 3") thì không nối vào dòng trước
_LIST_START = re.compile(
    r"^\s*(?:[-–•]|[+*]\s|\d{1,3}[.)]\s|[a-zđ][.)]\s|[IVXLC]+[.)]\s|Điều\s+\d+\b"
    r"|[^\s:|]+(?:\s[^\s:|]+){0,4}:\s)",      # nhãn biểu mẫu: "Địa chỉ: ...", "Thời gian: ..."
    re.I,
)
_TABLE_ROW = re.compile(r"^\s*\d{1,3}\s+(\S)")  # hàng của bảng: "1 Máy in ..." (chữ sau số viết hoa)


def _starts_new_item(line: str) -> bool:
    if _LIST_START.match(line):
        return True
    m = _TABLE_ROW.match(line)
    return bool(m and m.group(1).isupper())


def reflow(text: str) -> str:
    """Nối các dòng bị ngắt do hết chiều ngang trang thành một đoạn.

    Tesseract tách đoạn bằng dòng trống. Trong một đoạn, chỉ nối dòng sau vào dòng trước
    khi dòng trước dài gần tới lề phải và chưa kết thúc câu (tức là bị ngắt dòng tự nhiên),
    để không gộp nhầm tiêu đề, danh sách hay phần chữ ký.
    """
    lengths = sorted(len(l.strip()) for l in text.split("\n") if l.strip())
    if not lengths:
        return ""
    full_width = lengths[int(len(lengths) * 0.9)] if len(lengths) >= 5 else lengths[-1]
    threshold = max(full_width * 0.75, 30)
    out: list[str] = []
    for block in re.split(r"\n[ \t]*\n", text):
        lines = [l.strip() for l in block.split("\n") if l.strip()]
        if not lines:
            continue
        cur = prev = lines[0]
        for line in lines[1:]:
            # Dòng trước đã kết thúc câu (. : ; ! ?) thì coi như hết ý, không nối
            wrapped = len(prev) >= threshold and prev[-1] not in ".:;!?"
            if wrapped and not _starts_new_item(line):
                cur += " " + line
            else:
                out.append(cur)
                cur = line
            prev = line
        out.append(cur)
        out.append("")
    return "\n".join(out).strip()


SCAN_WHITE_LEVEL = 185   # mức xám từ đây trở lên coi là nền (dấu chìm, chữ thấm mặt sau)


def clean_scan(image: Image.Image, white_level: int = SCAN_WHITE_LEVEL) -> Image.Image:
    """Làm sạch trang scan ĐỦ NÉT (>= 200 dpi) trước khi đưa vào Tesseract.

    Văn bản scan thường có dấu chìm chéo màu xám ("Vanthu..._15/03/2026"), chữ mặt sau thấm qua và
    con dấu đỏ đè lên chữ. Nét chữ in đen đậm hơn hẳn các thứ đó, nên kéo giãn mức xám
    (xám >= white_level thành trắng) xoá được chúng mà vẫn giữ nét chữ. Pixel ĐỎ rõ (con dấu) bị đưa
    về trắng; mực xanh/đen GIỮ NGUYÊN vì số văn bản và ngày ký thường viết tay bằng bút bi xanh.
    KHÔNG dùng cho scan thô (~72-150 dpi): ở đó nét chữ và dấu thanh chỉ là vài pixel xám,
    kéo giãn sẽ xoá luôn dấu.

    Chỉ dùng Pillow (không dùng numpy): bản cài đặt không kèm numpy, numpy chỉ có khi tải Vintern.
    """
    from PIL import ImageMath

    r, g, b = (c.convert("F") for c in image.convert("RGB").split())
    out = ImageMath.lambda_eval(
        lambda m: m["min"](
            m["max"]((m["r"] + m["g"] + m["b"]) * (255.0 / (3 * white_level)),   # xám trung bình, kéo giãn
                     (m["r"] - m["max"](m["g"], m["b"]) > 60) * 255.0),           # pixel đỏ rõ -> trắng
            255.0),
        r=r, g=g, b=b,
    )
    return out.convert("L")


def ocr(
    image: Image.Image, psm: int = 3, dpi: Optional[int] = None, join_lines: bool = True, lang: str = LANG
) -> str:
    exe = find_tesseract()
    ok, why = availability()
    if not ok or exe is None:
        raise RuntimeError(why)
    if not (TESSDATA_DIR / f"{lang}.traineddata").is_file():
        raise RuntimeError(f"Không có model {lang}.traineddata trong {TESSDATA_DIR}")
    # tesseract.exe không nhận được đường dẫn có dấu tiếng Việt qua tham số dòng lệnh (vd thư mục
    # người dùng "C:\Users\Nguyễn"). Vì vậy không truyền đường dẫn nào cả: ảnh gửi qua stdin,
    # còn thư mục dữ liệu ghi theo đường dẫn tương đối so với thư mục làm việc.
    buf = io.BytesIO()
    image.convert("RGB").save(buf, format="PNG")
    cmd = [
        str(exe), "stdin", "stdout",
        "--tessdata-dir", TESSDATA_DIR.name,
        "-l", lang,
        "--oem", "1",  # LSTM – tessdata_best chỉ có mô hình LSTM
        "--psm", str(int(psm)),
    ]
    if dpi:
        cmd += ["--dpi", str(int(dpi))]
    proc = subprocess.run(
        cmd,
        input=buf.getvalue(),
        capture_output=True,
        timeout=600,
        cwd=str(TESSDATA_DIR.parent),
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    if proc.returncode != 0:
        err = proc.stderr.decode("utf-8", "replace").strip()[-400:]
        raise RuntimeError(f"Tesseract lỗi (mã {proc.returncode}): {err}")
    text = proc.stdout.decode("utf-8", "replace").replace("\x0c", "")
    text = text.replace("\r\n", "\n").replace("\r", "\n").strip()  # tesseract trên Windows xuất CRLF
    return reflow(text) if join_lines else text


def _ssl_context():
    """Kho chứng chỉ của Windows cộng bộ chứng chỉ gốc của certifi.

    Python chỉ đọc những chứng chỉ gốc đang có sẵn trong Windows. Máy mới cài và Windows Sandbox
    chỉ có vài chứng chỉ gốc (Windows tải thêm khi trình duyệt cần), nên chỉ dùng kho Windows thì
    tải từ GitHub báo CERTIFICATE_VERIFY_FAILED. Vẫn giữ kho Windows để mạng công ty có proxy
    kiểm tra HTTPS (chứng chỉ riêng cài trong Windows) vẫn tải được."""
    import ssl

    ctx = ssl.create_default_context()
    try:
        import certifi

        ctx.load_verify_locations(cafile=certifi.where())
    except (ImportError, OSError):
        pass
    return ctx


def download_tessdata() -> Path:
    """Tải vie.traineddata (tessdata_best) về models/tessdata_best nếu chưa có."""
    import urllib.request

    dest = TESSDATA_DIR / f"{LANG}.traineddata"
    if not dest.is_file():
        TESSDATA_DIR.mkdir(parents=True, exist_ok=True)
        tmp = dest.with_suffix(".part")
        opener = urllib.request.build_opener(urllib.request.HTTPSHandler(context=_ssl_context()))
        with opener.open(TESSDATA_URL, timeout=60) as resp, open(tmp, "wb") as f:
            shutil.copyfileobj(resp, f, 1 << 20)
        tmp.replace(dest)
    return dest
