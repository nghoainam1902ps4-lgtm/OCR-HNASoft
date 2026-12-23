"""Web app thử OCR trên CPU: PDF / ảnh -> Word (.docx), Excel (.xlsx).

Model chọn được: Vintern-1B-v3_5 hoặc Tesseract 5 (tessdata_best tiếng Việt).

Chạy:  .venv\\Scripts\\python.exe app.py   rồi mở http://127.0.0.1:8686
"""
from __future__ import annotations

import os
import queue
import re
import shutil
import socket
import subprocess
import sys
import threading
import time
import uuid
import webbrowser
from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Optional

os.environ.setdefault("HF_HUB_OFFLINE", "1")  # model đã nằm sẵn trong thư mục models/
os.environ.setdefault("TOKENIZERS_PARALLELISM", "false")

import pymupdf
import uvicorn
from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse
from PIL import Image, ImageOps
from starlette.datastructures import Headers

import bang_bieu
import kieu_van_ban
import spell_correct
import tesseract_engine
import vintern_libs
from docx_export import build_docx
from nd30_docx import PageInput, build_docx_nd30
from xlsx_export import build_xlsx
from download_model import MODEL_DIR as VINTERN_DIR
from download_model import vintern_complete

vintern_libs.activate()  # thư viện Vintern tải về sau khi cài (nếu đã tải)

VINTERN_NOT_INSTALLED = (
    "Bản cài này không kèm thư viện của Vintern (PyTorch, transformers)."
)
VINTERN_NOT_DOWNLOADED = "Chưa tải Vintern. Bấm «Tải Vintern» để tải về máy."


class _VinternNotInstalled:
    """Thế chỗ engine khi bản cài chỉ có Tesseract (không có torch/transformers)."""

    state = "missing"
    error = None
    load_seconds = 0.0
    threads = max(1, (os.cpu_count() or 2) // 2)

    def load(self):
        raise RuntimeError(VINTERN_NOT_INSTALLED)


DEFAULT_PROMPT = ""
engine = _VinternNotInstalled()
VINTERN_LIBS = False


def _enable_vintern() -> bool:
    """Nạp ocr_engine (cần torch/transformers). Gọi lúc mở app và sau khi tải xong thư viện."""
    global DEFAULT_PROMPT, engine, VINTERN_LIBS
    if VINTERN_LIBS:
        return True
    vintern_libs.activate()
    try:
        from ocr_engine import DEFAULT_PROMPT as prompt, engine as eng
    except Exception as exc:  # noqa: BLE001  (thiếu gói, hoặc DLL của torch không nạp được)
        if vintern_libs.installed():
            print("LOI nap thu vien Vintern:", exc, flush=True)
        return False
    DEFAULT_PROMPT, engine, VINTERN_LIBS = prompt, eng, True
    return True


_enable_vintern()


def _vintern_downloadable() -> bool:
    """Bản cài có danh sách thư viện để tải (hoặc thư viện đã có) và còn thiếu thư viện hoặc model."""
    if not (VINTERN_LIBS or vintern_libs.manifest() is not None):
        return False
    return not (VINTERN_LIBS and vintern_complete())

BASE_DIR = Path(__file__).parent
UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "outputs"
STATIC_DIR = BASE_DIR / "static"
HOST = "127.0.0.1"
PORT = int(os.environ.get("OCR_PORT", "8686"))
PDF_DPI = 200            # Vintern tự thu ảnh về các ô 448px nên không cần cao hơn
TESSERACT_PDF_DPI = 300  # PDF chữ vector: Tesseract đọc tốt nhất ở khoảng 300 dpi
ENGINE_NAMES = {
    "vintern": "Vintern-1B-v3_5",
    "tesseract": "Tesseract 5 – tessdata_best (tiếng Việt)",
}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff"}
ALLOWED_EXTS = IMAGE_EXTS | {".pdf"}

for d in (UPLOAD_DIR, OUTPUT_DIR):
    d.mkdir(exist_ok=True)


# ----------------------------------------------------------------------------
# Job
# ----------------------------------------------------------------------------
@dataclass
class Page:
    label: str            # tên hiển thị, vd "hopdong.pdf – trang 2"
    source: Path          # file gốc
    page_index: int = 0   # chỉ số trang trong PDF (0-based); ảnh = 0
    status: str = "pending"   # pending | running | done | cancelled | error
    text: str = ""
    tokens: int = 0
    seconds: float = 0.0
    has_preview: bool = False
    truncated: bool = False   # chạm giới hạn token => có thể thiếu phần cuối trang
    careful: bool = False     # đã đọc kỹ (đọc nhiều lần rồi bỏ phiếu)
    model: str = ""           # model Tesseract thật sự dùng cho trang (có thể là bản cho quét thô)
    layout: Optional[dict] = None   # vị trí các dòng chữ (Tesseract) – để xuất Word theo thể thức NĐ 30
    confidence: float = 0.0   # độ tin cậy trung bình Tesseract báo cho lần đọc đầu (0 = không đo)
    scan_dpi: int = 0         # độ phân giải gốc nếu trang PDF là ảnh scan
    stage: str = ""           # bước đang chạy trong trang (vd "spell" = đang sửa chính tả)
    fixes: List[spell_correct.Fix] = field(default_factory=list)   # chỗ ChinhtaAI đã sửa / cần xem
    spell_seconds: float = 0.0
    spell_error: str = ""


@dataclass
class Job:
    id: str
    name: str
    opts: dict
    pages: List[Page] = field(default_factory=list)
    status: str = "queued"    # queued | running | done | cancelled | error
    error: Optional[str] = None
    cancel: bool = False
    created: float = field(default_factory=time.time)
    started: Optional[float] = None
    finished: Optional[float] = None
    docx_path: Optional[Path] = None

    @property
    def dir(self) -> Path:
        return UPLOAD_DIR / self.id

    @property
    def engine_name(self) -> str:
        if self.opts["engine"] == "tesseract":
            lang = self.opts["tess_lang"]
            return f"Tesseract 5 – {lang} ({tesseract_engine.lang_label(lang)})"
        return ENGINE_NAMES[self.opts["engine"]]

    def to_dict(self) -> dict:
        now = time.time()
        return {
            "id": self.id,
            "name": self.name,
            "engine": self.opts["engine"],
            "tess_lang": self.opts.get("tess_lang", ""),
            "engine_name": self.engine_name,
            "status": self.status,
            "error": self.error,
            "queue_position": _queue_position(self),
            "elapsed": round((self.finished or now) - self.started, 1) if self.started else 0,
            "has_docx": bool(self.docx_path and self.docx_path.exists()),
            "docx_name": self.docx_path.name if self.docx_path else None,
            "pages": [
                {
                    "label": p.label,
                    "status": p.status,
                    "text": p.text,
                    "tokens": p.tokens,
                    "seconds": round(p.seconds, 1),
                    "has_preview": p.has_preview,
                    "truncated": p.truncated,
                    "careful": p.careful,
                    "model": p.model,
                    "confidence": round(p.confidence, 1),
                    "stage": p.stage,
                    "fixes": [f.to_dict() for f in p.fixes],
                    "spell_seconds": round(p.spell_seconds, 1),
                    "spell_error": p.spell_error,
                }
                for p in self.pages
            ],
        }


JOBS: dict[str, Job] = {}
JOB_QUEUE: "queue.Queue[Job]" = queue.Queue()


def _queue_position(job: Job) -> int:
    if job.status != "queued":
        return 0
    return 1 + sum(1 for j in JOBS.values() if j.status == "queued" and j.created < job.created)


# ----------------------------------------------------------------------------
# Xử lý
# ----------------------------------------------------------------------------
def _parse_page_range(spec: str, n_pages: int) -> List[int]:
    """'1-3,5' -> [0,1,2,4]. Chuỗi rỗng = tất cả các trang."""
    spec = (spec or "").strip()
    if not spec:
        return list(range(n_pages))
    picked: List[int] = []
    for part in re.split(r"[,;\s]+", spec):
        if not part:
            continue
        m = re.fullmatch(r"(\d+)(?:\s*-\s*(\d+))?", part)
        if not m:
            raise ValueError(f"Khoảng trang không hợp lệ: '{part}' (ví dụ đúng: 1-3,5)")
        a = int(m.group(1))
        b = int(m.group(2)) if m.group(2) else a
        if a > b:
            a, b = b, a
        for n in range(a, b + 1):
            if 1 <= n <= n_pages and (n - 1) not in picked:
                picked.append(n - 1)
    if not picked:
        raise ValueError(f"Không có trang nào nằm trong khoảng '{spec}' (file có {n_pages} trang)")
    return picked


def _tesseract_pdf_dpi(page: Page) -> int:
    """Độ phân giải render trang PDF cho Tesseract.

    PDF scan (cả trang là một ảnh): render đúng độ phân giải gốc của ảnh, vì phóng to/thu nhỏ
    làm nhoè dấu tiếng Việt và giảm độ chính xác. PDF chữ vector: 300 dpi.
    Ghi page.scan_dpi = độ phân giải gốc của ảnh scan (0 nếu không phải trang scan).
    """
    page.scan_dpi = 0
    try:
        with pymupdf.open(str(page.source)) as doc:
            pg = doc[page.page_index]
            page_area = abs(pg.rect.width * pg.rect.height) or 1.0
            for info in pg.get_image_info():
                x0, y0, x1, y1 = info["bbox"]
                width_pt = x1 - x0
                if width_pt <= 0 or (width_pt * (y1 - y0)) / page_area < 0.8:
                    continue
                native = round(info["width"] / (width_pt / 72.0))
                page.scan_dpi = native
                if native < 120:      # scan quá thô: phóng gấp đôi để chữ đủ lớn
                    native *= 2
                return int(min(max(native, 100), 400))
    except Exception:  # noqa: BLE001
        pass
    return TESSERACT_PDF_DPI


def _image_scan_dpi(img: Image.Image) -> int:
    """Độ phân giải ước lượng của ảnh tải lên: theo thông tin dpi trong file nếu có, không thì coi chiều ngang
    ảnh là chiều ngang trang A4 (dọc 8,27 inch, ngang 11,69 inch). Chỉ dùng để chọn model cho bản quét thô."""
    dpi = img.info.get("dpi")
    try:
        if dpi and float(dpi[0]) >= 50:
            return int(round(float(dpi[0])))
    except (TypeError, ValueError, IndexError):
        pass
    return int(round(img.width / (8.27 if img.width <= img.height else 11.69)))


def _load_page_image(page: Page, dpi: int = PDF_DPI) -> Image.Image:
    if page.source.suffix.lower() == ".pdf":
        with pymupdf.open(str(page.source)) as doc:
            pix = doc[page.page_index].get_pixmap(dpi=dpi, colorspace=pymupdf.csRGB, alpha=False)
            return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    img = Image.open(str(page.source))
    try:
        img.seek(page.page_index)  # TIFF nhiều trang
    except EOFError:
        pass
    img = ImageOps.exif_transpose(img)
    if img.mode in ("RGBA", "LA", "P"):
        img = img.convert("RGBA")
        bg = Image.new("RGB", img.size, "white")
        bg.paste(img, mask=img.split()[-1])
        return bg
    return img.convert("RGB")


def _clean_output(text: str) -> str:
    text = text.strip()
    text = re.sub(r"^```(?:markdown|md|text)?\s*\n", "", text)
    text = re.sub(r"\n```\s*$", "", text)
    return text.strip()


def _output_path(job: Job) -> Path:
    stem = re.sub(r'[\\/:*?"<>|]+', "_", Path(job.name).stem).strip() or "ket_qua"
    tag = job.opts["engine"]
    if tag == "tesseract" and job.opts["tess_lang"] != tesseract_engine.LANG:
        tag = f"tesseract-{job.opts['tess_lang']}"   # vd ..._tesseract-vie_ft_... để so với bản gốc
    return OUTPUT_DIR / f"{stem}_{tag}_{time.strftime('%Y%m%d_%H%M%S')}.docx"


def _spell_page(page: Page) -> None:
    """Sửa chính tả văn bản OCR của trang bằng ChinhtaAI. Lỗi thì giữ nguyên văn bản OCR."""
    page.stage = "spell"
    t0 = time.time()
    errors: list = []
    try:
        page.text, page.fixes = spell_correct.correct_text(page.text, errors=errors)
        if errors:
            page.spell_error = f"ChinhtaAI bỏ qua {len(errors)} dòng do lỗi bên trong nó (các dòng đó giữ nguyên OCR)."
            print("ChinhtaAI bo qua dong:", errors[0], flush=True)
    except Exception as exc:  # noqa: BLE001
        page.spell_error = f"Không sửa được chính tả: {exc}"
        print("LOI sua chinh ta:", exc, flush=True)
    page.spell_seconds = time.time() - t0
    page.stage = ""


def _run_job(job: Job):
    job.status = "running"
    job.started = time.time()
    opts = job.opts
    try:
        for idx, page in enumerate(job.pages):
            if job.cancel:
                break
            page.status = "running"
            use_tesseract = opts["engine"] == "tesseract"
            is_pdf = page.source.suffix.lower() == ".pdf"
            dpi = _tesseract_pdf_dpi(page) if use_tesseract and is_pdf else PDF_DPI
            image = _load_page_image(page, dpi)

            preview = image.copy()
            preview.thumbnail((1400, 1400))
            preview.save(job.dir / f"preview_{idx}.jpg", quality=85)
            page.has_preview = True

            t0 = time.time()
            if use_tesseract:
                # scan đủ nét: xoá dấu chìm xám, chữ thấm mặt sau, dấu đỏ trước khi nhận dạng
                ocr_image = tesseract_engine.clean_scan(image) if page.scan_dpi >= 200 else image
                if not is_pdf:
                    page.scan_dpi = _image_scan_dpi(image)
                page.model = tesseract_engine.model_for(opts["tess_lang"], page.scan_dpi)
                tables = None
                if opts.get("tables", True):
                    # bảng kẻ khung: chữ trong bảng ghi thành bảng (markdown) theo vị trí từng từ
                    tables = bang_bieu.detect(ocr_image, (dpi if is_pdf else page.scan_dpi) or 300) or None
                ocr_opts = dict(psm=opts["psm"], join_lines=opts["join_lines"], lang=page.model, tables=tables)
                doubts = []
                ocr_dpi = dpi if is_pdf else None
                mode = opts.get("careful", "auto")   # auto | on | off
                first = None
                if mode != "on":
                    first = tesseract_engine.ocr_result(ocr_image, dpi=ocr_dpi, **ocr_opts)
                    page.text, page.confidence, page.layout = first.text, first.confidence, first.layout
                if mode == "on" or (mode == "auto" and tesseract_engine.needs_careful(first)):
                    page.stage = "careful"
                    page.careful = True
                    page.text, doubts, page.layout = tesseract_engine.ocr_careful(
                        ocr_image, dpi=ocr_dpi, line_height=first.line_height if first else 0.0, **ocr_opts)
                    page.stage = ""
                ocr_text = page.text
                if opts.get("spell"):
                    _spell_page(page)
                if doubts:
                    page.fixes = spell_correct.add_doubts(ocr_text, page.fixes, doubts)
                page.seconds = time.time() - t0
                page.status = "done"
                continue

            def on_progress(steps: int, partial: str, _page=page, _t0=t0):
                _page.tokens = steps
                _page.text = partial
                _page.seconds = time.time() - _t0

            text, steps = engine.ocr(
                image,
                prompt=opts["prompt"],
                max_num=opts["max_num"],
                num_beams=opts["num_beams"],
                max_new_tokens=opts["max_new_tokens"],
                repetition_penalty=opts["repetition_penalty"],
                on_progress=on_progress,
                should_cancel=lambda: job.cancel,
            )
            page.text = _clean_output(text)
            page.tokens = steps
            page.seconds = time.time() - t0
            page.status = "cancelled" if job.cancel else "done"
            page.truncated = not job.cancel and steps >= opts["max_new_tokens"]

        texts = [spell_correct.mark(p.text, p.fixes) if p.fixes else p.text
                 for p in job.pages if p.status in ("done", "cancelled") and p.text.strip()]
        if texts:
            job.docx_path = build_docx(texts, _output_path(job), page_break=opts["page_break"])
        job.status = "cancelled" if job.cancel else "done"
    except Exception as exc:  # noqa: BLE001
        job.error = f"{type(exc).__name__}: {exc}"
        job.status = "error"
        for p in job.pages:
            if p.status == "running":
                p.status = "error"
    finally:
        job.finished = time.time()
        for p in job.pages:
            if p.status == "pending":
                p.status = "cancelled"


def _drop_sources(job: Job) -> None:
    """Xoá bản sao file gốc (src_*) của tác vụ đã xong / lỗi / huỷ. Sau bước OCR không còn chỗ nào đọc lại file gốc:
    Word và Excel dựng từ chữ và vị trí chữ đang giữ trong bộ nhớ. Ảnh xem trước (preview_*) còn hiện trên trang
    nên giữ tới khi tắt app. Xoá không được (file đang mở) thì bỏ qua, lần dọn uploads sau sẽ xoá."""
    for f in job.dir.glob("src_*"):
        try:
            f.unlink()
        except OSError:
            pass


def _clean_uploads() -> None:
    """Xoá uploads\\ (bản sao file gốc, ảnh xem trước). File Word/Excel đã xuất trong outputs\\ thì giữ."""
    shutil.rmtree(UPLOAD_DIR, ignore_errors=True)


_console_handler = None   # giữ tham chiếu tới hàm đã đăng ký với Windows (ctypes không tự giữ)


def _clean_on_console_close() -> None:
    """Đóng cửa sổ đen (cách tắt app thường dùng), đăng xuất hay tắt máy thì Windows dừng tiến trình ngay, không
    chạy finally/atexit. Đăng ký hàm dọn uploads cho các sự kiện đó; trả 0 để Windows xử lý tiếp như cũ
    (Ctrl+C vẫn tới uvicorn). Không đăng ký được thì thôi: lần mở app sau vẫn dọn."""
    global _console_handler
    if os.name != "nt":
        return
    try:
        import ctypes

        @ctypes.WINFUNCTYPE(ctypes.c_int, ctypes.c_uint)
        def handler(event):
            if event in (2, 5, 6):   # CTRL_CLOSE_EVENT, CTRL_LOGOFF_EVENT, CTRL_SHUTDOWN_EVENT
                _clean_uploads()
            return 0

        if ctypes.windll.kernel32.SetConsoleCtrlHandler(handler, 1):
            _console_handler = handler
    except Exception:  # noqa: BLE001
        pass


def _vintern_status() -> tuple[str, str]:
    """(trạng thái, ghi chú). Trạng thái: missing | idle | loading | ready | error."""
    if not VINTERN_LIBS or (engine.state != "ready" and not vintern_complete()):
        if DOWNLOAD.state == "running":
            return "missing", "Đang tải Vintern…"
        return "missing", VINTERN_NOT_DOWNLOADED if _vintern_downloadable() else VINTERN_NOT_INSTALLED
    if engine.state == "error":
        return "error", engine.error or ""
    return engine.state, "" if engine.state == "ready" else "Đang nạp model…"


class VinternDownload:
    """Tải Vintern bằng tiến trình con `download_model.py vintern`: thư viện (PyTorch, transformers...
    ~240 MB, nếu bản cài chưa có) rồi model (3,5 GB).

    Chạy riêng vì app đặt HF_HUB_OFFLINE=1 và huggingface_hub đọc biến đó ngay lúc import.
    Tiến độ = dung lượng wheel đã tải + dung lượng thư mục model (gồm cả file .incomplete đang tải dở)."""

    MODEL_BYTES = 3_758_000_000
    LOG = BASE_DIR / "models" / "tai_vintern.log"

    def __init__(self):
        self.state = "idle"  # idle | running | done | error | cancelled
        self.error: Optional[str] = None
        self.proc: Optional[subprocess.Popen] = None
        self._lock = threading.Lock()

    @staticmethod
    def model_bytes() -> int:
        if vintern_complete():
            return VinternDownload.MODEL_BYTES
        if not VINTERN_DIR.is_dir():
            return 0
        total = 0
        for f in VINTERN_DIR.rglob("*"):
            try:
                if f.is_file():
                    total += f.stat().st_size
            except OSError:
                pass  # file vừa bị đổi tên (.incomplete -> tên thật)
        return total

    def info(self) -> dict:
        libs_needed = not VINTERN_LIBS or vintern_libs.installed()  # chạy từ .venv thì không tải thư viện
        libs_total = vintern_libs.total_bytes() if libs_needed else 0
        libs_done = vintern_libs.downloaded_bytes() if libs_needed else 0
        if VINTERN_LIBS or vintern_libs.installed():
            phase = "model"
        elif libs_total and libs_done >= libs_total:
            phase = "extract"
        else:
            phase = "libs"
        return {
            "state": self.state,
            "error": self.error,
            "phase": phase,
            "bytes": min(libs_done, libs_total) + self.model_bytes(),
            "total": libs_total + self.MODEL_BYTES,
            "can_download": _vintern_downloadable(),
        }

    def start(self) -> None:
        with self._lock:
            if self.state == "running":
                return
            if not _vintern_downloadable():
                raise RuntimeError(VINTERN_NOT_INSTALLED)
            VINTERN_DIR.parent.mkdir(parents=True, exist_ok=True)
            env = dict(os.environ, HF_HUB_OFFLINE="0", PYTHONIOENCODING="utf-8")
            log = open(self.LOG, "w", encoding="utf-8", errors="replace")
            self.proc = subprocess.Popen(
                [sys.executable, str(BASE_DIR / "download_model.py"), "vintern"],
                cwd=str(BASE_DIR), env=env, stdout=log, stderr=subprocess.STDOUT,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            log.close()
            self.state, self.error = "running", None
            threading.Thread(target=self._wait, args=(self.proc,), daemon=True).start()

    def cancel(self) -> None:
        proc = self.proc
        if self.state == "running" and proc and proc.poll() is None:
            self.state = "cancelled"
            if os.name == "nt":  # dừng cả tiến trình con của huggingface_hub
                subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)], capture_output=True)
            else:
                proc.kill()

    def _wait(self, proc: subprocess.Popen) -> None:
        code = proc.wait()
        if self.state == "cancelled":
            return
        if code == 0 and vintern_complete() and _enable_vintern():
            self.state = "done"
            print("Da tai xong Vintern.", flush=True)
            try:
                engine.load()
            except Exception as exc:  # noqa: BLE001
                print("LOI nap model:", exc, flush=True)
            return
        self.state = "error"
        if code == 0 and vintern_complete():
            self.error = "Đã tải xong nhưng không nạp được thư viện Vintern (PyTorch). Thử mở lại app."
            return
        try:
            lines = [ln for ln in self.LOG.read_text(encoding="utf-8", errors="replace").splitlines() if ln.strip()]
        except OSError:
            lines = []
        err = next((ln for ln in reversed(lines) if "LOI" in ln or "Error" in ln), lines[-1] if lines else "")
        network = ("ConnectionError", "ProxyError", "Max retries", "getaddrinfo", "timed out", "SSLError",
                   "CERTIFICATE_VERIFY_FAILED", "LocalEntryNotFoundError", "urlopen error", "URLError")
        if any(k in err for k in network):
            where = "huggingface.co" if vintern_libs.installed() or VINTERN_LIBS else "pypi.org / download.pytorch.org"
            self.error = f"Không kết nối được tới máy chủ {where} (chi tiết trong {self.LOG.name})."
        else:
            self.error = (err or f"Tiến trình tải dừng với mã {code}.")[:300]


DOWNLOAD = VinternDownload()


def _worker():
    if _vintern_status()[0] == "missing":
        print("Vintern chua duoc cai/tai - chi dung duoc Tesseract.", flush=True)
    else:
        try:
            print("Dang nap model Vintern-1B-v3_5 (CPU)...", flush=True)
            engine.load()
            print(f"Model san sang sau {engine.load_seconds:.1f}s ({engine.threads} luong CPU).", flush=True)
        except Exception as exc:  # noqa: BLE001
            print("LOI nap model:", exc, flush=True)
    while True:
        job = JOB_QUEUE.get()
        try:
            if job.cancel:
                job.status = "cancelled"
                job.finished = time.time()
                continue
            if job.opts["engine"] == "vintern" and engine.state != "ready":
                try:
                    engine.load()
                except Exception as exc:  # noqa: BLE001
                    job.status, job.error, job.finished = "error", f"Không nạp được model: {exc}", time.time()
                    continue
            _run_job(job)
        finally:
            _drop_sources(job)   # tác vụ đã ở trạng thái cuối (xong / lỗi / huỷ): không giữ bản scan trên đĩa


# ----------------------------------------------------------------------------
# API
# ----------------------------------------------------------------------------
app = FastAPI(title="Vintern OCR")

# Chỉ nhận yêu cầu từ chính trang của app trên máy này (bản .NET cùng quy tắc). Trang web lạ đang mở trong trình duyệt
# gửi được POST multipart / không có thân tới 127.0.0.1 mà không qua bước hỏi trước CORS: thay vie_agri.traineddata,
# bắt tải Vintern, tạo tác vụ. Cổng cố định (OCR_PORT, mặc định 8686; cổng bận thì app không mở cổng khác).
LOCAL_HOSTS = (f"127.0.0.1:{PORT}", f"localhost:{PORT}")
LOCAL_ORIGINS = tuple(f"http://{h}" for h in LOCAL_HOSTS)
NOT_LOCAL = "Chỉ nhận yêu cầu từ chính trang của app trên máy này."


def _foreign_request(host: Optional[str], origin: Optional[str], fetch_site: Optional[str]) -> bool:
    """True nếu yêu cầu không đến từ trang của app: Host không phải 127.0.0.1/localhost đúng cổng (tên miền lạ trỏ
    về máy này), hoặc có Origin khác địa chỉ app, hoặc Sec-Fetch-Site = cross-site. Trang web không tự đặt được ba
    header này. Không có Origin lẫn Sec-Fetch-Site (script kiểm tra, urllib) thì vẫn nhận."""
    if (host or "").strip().lower() not in LOCAL_HOSTS:
        return True
    if origin is not None and origin not in LOCAL_ORIGINS:
        return True
    return fetch_site is not None and fetch_site.strip().lower() == "cross-site"


class _LocalOnly:
    """Middleware: trả 403 cho MỌI yêu cầu HTTP không đến từ trang của app (xem _foreign_request)."""

    def __init__(self, inner):
        self.inner = inner

    async def __call__(self, scope, receive, send):
        if scope["type"] == "http":
            h = Headers(scope=scope)
            if _foreign_request(h.get("host"), h.get("origin"), h.get("sec-fetch-site")):
                await JSONResponse({"detail": NOT_LOCAL}, status_code=403)(scope, receive, send)
                return
        await self.inner(scope, receive, send)


app.add_middleware(_LocalOnly)


@app.get("/")
def index():
    return FileResponse(STATIC_DIR / "index.html", headers={"Cache-Control": "no-store"})


# Trang "Huấn luyện Tesseract" (chỉ có khi chạy từ mã nguồn, bản cài đặt không kèm thư mục finetune)
try:
    import finetune_web

    app.include_router(finetune_web.router)
    FINETUNE_OK = finetune_web.available()[0]
except Exception:  # noqa: BLE001
    FINETUNE_OK = False


@app.get("/static/{name}")
def static_file(name: str):
    """Tệp phụ của trang chính (màn hình cài đặt thể thức)."""
    types = {"kieu.js": "text/javascript; charset=utf-8", "kieu.css": "text/css; charset=utf-8"}
    if name not in types:
        raise HTTPException(404, "Không có file.")
    return FileResponse(STATIC_DIR / name, media_type=types[name], headers={"Cache-Control": "no-store"})


@app.get("/finetune")
def finetune_page():
    if not FINETUNE_OK:
        raise HTTPException(404, "Bản này không có phần huấn luyện Tesseract.")
    return FileResponse(STATIC_DIR / "finetune.html", headers={"Cache-Control": "no-store"})


def _engines_info() -> list[dict]:
    tess_ok, tess_note = tesseract_engine.availability()
    vintern_state, vintern_note = _vintern_status()
    return [
        {
            "id": "vintern",
            "name": ENGINE_NAMES["vintern"],
            "available": vintern_state not in ("missing", "error"),
            "note": vintern_note,
        },
        {
            "id": "tesseract",
            "name": ENGINE_NAMES["tesseract"],
            "available": tess_ok,
            "note": tess_note,
            "langs": tesseract_engine.list_langs() if tess_ok else [],
            "lang_labels": {lang: tesseract_engine.lang_label(lang) for lang in tesseract_engine.list_langs()},
            "default_lang": tesseract_engine.default_lang(),
            "agri_updated": tesseract_engine.lang_updated(tesseract_engine.AGRI_LANG),
        },
    ]


def _spell_info() -> dict:
    ok, note = spell_correct.availability()
    return {"available": ok, "note": note, "loaded": spell_correct.is_loaded()}


@app.get("/api/status")
def status():
    vintern_state, vintern_note = _vintern_status()
    return {
        "model": vintern_state,
        "error": vintern_note if vintern_state in ("missing", "error") else None,
        "threads": engine.threads,
        "load_seconds": round(engine.load_seconds, 1),
        "default_prompt": DEFAULT_PROMPT,
        "engines": _engines_info(),
        "finetune": FINETUNE_OK,
        "vintern_download": DOWNLOAD.info(),
        "spell": _spell_info(),
    }


@app.post("/api/vintern/download")
def vintern_download():
    if vintern_complete():
        return DOWNLOAD.info()
    try:
        DOWNLOAD.start()
    except Exception as exc:  # noqa: BLE001
        raise HTTPException(400, str(exc)) from exc
    return DOWNLOAD.info()


@app.post("/api/vintern/download/cancel")
def vintern_download_cancel():
    DOWNLOAD.cancel()
    return DOWNLOAD.info()


@app.post("/api/tessdata/vie_agri")
async def update_agri_tessdata(file: UploadFile = File(...), last_modified: float = Form(0)):
    """Thay vie_agri.traineddata bằng bản fine-tune mới người dùng chọn (file nào cũng được, lưu thành vie_agri)."""
    data = await file.read()
    try:
        dest = tesseract_engine.replace_lang(
            tesseract_engine.AGRI_LANG, data, source_mtime=last_modified / 1000 if last_modified else None
        )
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc
    print(f"Da cap nhat {dest.name} tu file {file.filename} ({len(data) / 1048576:.1f} MB).", flush=True)
    return {"ok": True, "source": file.filename, "updated": tesseract_engine.lang_updated(tesseract_engine.AGRI_LANG)}


@app.post("/api/jobs")
async def create_job(
    files: List[UploadFile] = File(...),
    engine_id: str = Form("tesseract", alias="engine"),
    psm: int = Form(3),
    join_lines: bool = Form(True),
    tables: bool = Form(True),   # dựng lại bảng kẻ khung (bang_bieu.py)
    tess_lang: str = Form(""),  # để trống = mặc định (vie_agri nếu có)
    prompt: str = Form(DEFAULT_PROMPT),
    max_num: int = Form(6),
    num_beams: int = Form(1),
    max_new_tokens: int = Form(2048),
    repetition_penalty: float = Form(1.1),
    pages: str = Form(""),
    page_break: bool = Form(True),
    spell: bool = Form(False),
    careful: str = Form("auto"),  # đọc kỹ (đọc nhiều lần rồi bỏ phiếu): auto = khi độ tin cậy thấp | on | off
):
    if not files:
        raise HTTPException(400, "Chưa chọn file.")
    if engine_id not in ENGINE_NAMES:
        raise HTTPException(400, f"Không có model '{engine_id}'.")
    tess_lang = tess_lang or tesseract_engine.default_lang()
    if engine_id == "tesseract":
        ok, why = tesseract_engine.availability()
        if not ok:
            raise HTTPException(400, why)
        if tess_lang not in tesseract_engine.list_langs():
            raise HTTPException(400, f"Không có model Tesseract '{tess_lang}' trong models/tessdata_best.")
        if spell:
            ok, why = spell_correct.availability()
            if not ok:
                raise HTTPException(400, why)
    else:
        vintern_state, vintern_note = _vintern_status()
        if vintern_state == "missing":
            raise HTTPException(400, vintern_note)
    job_id = uuid.uuid4().hex[:12]
    job = Job(
        id=job_id,
        name=files[0].filename or "tai_lieu",
        opts={
            "engine": engine_id,
            "psm": psm if psm in tesseract_engine.PSM_MODES else 3,
            "join_lines": bool(join_lines),
            "tables": bool(tables),
            "tess_lang": tess_lang,
            "prompt": (prompt or DEFAULT_PROMPT).strip(),
            "max_num": min(max(int(max_num), 1), 12),
            "num_beams": min(max(int(num_beams), 1), 5),
            "max_new_tokens": min(max(int(max_new_tokens), 64), 4096),
            "repetition_penalty": min(max(float(repetition_penalty), 1.0), 3.0),
            "page_break": bool(page_break),
            "spell": bool(spell) and engine_id == "tesseract",
            "careful": {"true": "on", "false": "off"}.get(careful, careful)
            if careful in ("auto", "on", "off", "true", "false") else "auto",
        },
    )
    job.dir.mkdir(parents=True, exist_ok=True)
    rejected = None
    try:
        for i, up in enumerate(files):
            name = Path(up.filename or f"file_{i}").name
            ext = Path(name).suffix.lower()
            if ext not in ALLOWED_EXTS:
                raise ValueError(f"Không hỗ trợ định dạng '{ext}' ({name}). Chỉ nhận PDF và ảnh.")
            dest = job.dir / f"src_{i}{ext}"
            dest.write_bytes(await up.read())
            if ext == ".pdf":
                with pymupdf.open(str(dest)) as doc:
                    if doc.needs_pass:
                        raise ValueError(f"PDF '{name}' có mật khẩu, không đọc được.")
                    n_pages = doc.page_count
                for p in _parse_page_range(pages, n_pages):
                    job.pages.append(Page(label=f"{name} – trang {p + 1}/{n_pages}", source=dest, page_index=p))
            else:
                with Image.open(str(dest)) as im:
                    n_frames = getattr(im, "n_frames", 1)
                for f in range(n_frames):
                    label = name if n_frames == 1 else f"{name} – trang {f + 1}/{n_frames}"
                    job.pages.append(Page(label=label, source=dest, page_index=f))
        if not job.pages:
            raise ValueError("Không có trang nào để xử lý.")
    except ValueError as exc:
        rejected = str(exc)
    except Exception as exc:  # noqa: BLE001
        rejected = f"Không đọc được file: {exc}"
    if rejected is not None:
        # Bị từ chối: không để lại file vừa tải lên (chưa có tác vụ nào giữ). Xoá ở đây chứ không trong khối except:
        # ở trong đó PyMuPDF còn mở file PDF hỏng (traceback còn giữ), Windows không cho xoá.
        shutil.rmtree(job.dir, ignore_errors=True)
        raise HTTPException(400, rejected)
    JOBS[job_id] = job
    JOB_QUEUE.put(job)
    return job.to_dict()


def _get_job(job_id: str) -> Job:
    job = JOBS.get(job_id)
    if not job:
        raise HTTPException(404, "Không tìm thấy tác vụ.")
    return job


@app.get("/api/jobs/{job_id}")
def get_job(job_id: str):
    return _get_job(job_id).to_dict()


@app.post("/api/jobs/{job_id}/cancel")
def cancel_job(job_id: str):
    job = _get_job(job_id)
    job.cancel = True
    return {"ok": True}


@app.get("/api/jobs/{job_id}/preview/{idx}")
def preview(job_id: str, idx: int):
    job = _get_job(job_id)
    path = job.dir / f"preview_{int(idx)}.jpg"
    if not path.exists():
        raise HTTPException(404, "Chưa có ảnh xem trước.")
    return FileResponse(path, media_type="image/jpeg")


@app.get("/api/kieu-van-ban")
def kieu_van_ban_info():
    """Quy chuẩn thể thức cho Word căn chỉnh: thông số, bố cục màn hình, giới hạn hợp chuẩn, các quy chuẩn, kiểu dự phòng."""
    return kieu_van_ban.info()


@app.post("/api/kieu-van-ban")
async def kieu_van_ban_edit(request: Request):
    """Một hay nhiều trong {"luu": {...} | [...], "xoa": id | [...], "du_phong": id}. Chỉ nhận application/json (như /api/tu-dien của bản .NET):
    trang web lạ không gửi được kiểu này tới 127.0.0.1 nếu không qua bước hỏi trước CORS."""
    if not request.headers.get("content-type", "").lower().startswith("application/json"):
        raise HTTPException(415, "Cần gửi JSON.")
    try:
        body = await request.json()
    except Exception as exc:  # noqa: BLE001
        raise HTTPException(400, "JSON không hợp lệ.") from exc
    if not isinstance(body, dict):
        raise HTTPException(400, "JSON không hợp lệ.")
    try:
        return kieu_van_ban.edit(body)
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from exc


@app.get("/api/jobs/{job_id}/docx")
def download_docx(job_id: str, kieu: str = ""):
    """kieu=<mã kiểu văn bản> hoặc tu_dong: file Word căn chỉnh theo thể thức (dựng lại mỗi lần tải, vì kiểu có
    thể vừa được sửa; lưu cạnh file thường)."""
    job = _get_job(job_id)
    if not job.docx_path or not job.docx_path.exists():
        raise HTTPException(404, "Chưa có file Word.")
    path = job.docx_path
    if kieu and kieu != "plain":
        tag = "ND30" if kieu == kieu_van_ban.MAC_DINH else re.sub(r"[^A-Za-z0-9_]", "", kieu)
        path = path.with_name(f"{path.stem}_{tag}.docx")
        pages = [PageInput(spell_correct.mark(p.text, p.fixes) if p.fixes else p.text, p.layout)
                 for p in job.pages if p.status in ("done", "cancelled") and p.text.strip()]
        try:
            build_docx_nd30(pages, path, kieu)
        except Exception as exc:  # noqa: BLE001
            raise HTTPException(500, f"Không căn chỉnh được theo thể thức: {exc}") from exc
    return FileResponse(
        path,
        filename=path.name,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.get("/api/jobs/{job_id}/xlsx")
def download_xlsx(job_id: str, kieu: str = kieu_van_ban.TU_DONG):
    """File Excel: cả văn bản trên một trang tính, căn chỉnh theo kiểu văn bản như file Word (dựng khi tải). Bản OCR không có
    vị trí chữ (Vintern) thì theo file Word thường."""
    job = _get_job(job_id)
    if not job.docx_path:
        raise HTTPException(404, "Chưa có kết quả.")
    path = job.docx_path.with_suffix(".xlsx")
    pages = [PageInput(spell_correct.mark(p.text, p.fixes) if p.fixes else p.text, p.layout)
             for p in job.pages if p.status in ("done", "cancelled") and p.text.strip()]
    tmp = path.with_name(f"{path.stem}_{uuid.uuid4().hex[:8]}.tmp.docx")
    try:
        if any(p.layout for p in pages):
            build_docx_nd30(pages, tmp, kieu or kieu_van_ban.TU_DONG, nested=False)
        else:
            build_docx([p.text for p in pages], tmp, nested=False)
        build_xlsx(tmp, path)
    except Exception as exc:  # noqa: BLE001
        raise HTTPException(500, f"Không tạo được file Excel: {exc}") from exc
    finally:
        tmp.unlink(missing_ok=True)
    return FileResponse(path, filename=path.name, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:  # noqa: BLE001
        pass
    url = f"http://{HOST}:{PORT}"
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as probe:
        probe.settimeout(1)
        if probe.connect_ex((HOST, PORT)) == 0:
            print(f"\n  Cong {PORT} dang duoc dung - co the app da chay san. Mo {url}\n", flush=True)
            webbrowser.open(url)
            return
    shutil.rmtree(UPLOAD_DIR, ignore_errors=True)  # dọn file tạm của lần chạy trước
    UPLOAD_DIR.mkdir(exist_ok=True)
    _clean_on_console_close()
    threading.Thread(target=_worker, daemon=True).start()
    print(f"\n  App OCR tieng Viet dang chay tai: {url}\n  (Nhan Ctrl+C de tat)\n", flush=True)
    if os.environ.get("OCR_NO_BROWSER") != "1":
        threading.Timer(1.5, lambda: webbrowser.open(url)).start()
    try:
        uvicorn.run(app, host=HOST, port=PORT, log_level="warning")
    finally:
        # Tắt bằng Ctrl+C: dọn ngay, không đợi lần mở sau. Không dùng atexit vì OCR-TiengViet.exe của bản đóng gói
        # thoát bằng os._exit (sitecustomize), atexit không chạy. Chỉ tới đây khi chính tiến trình này giữ cổng.
        _clean_uploads()


if __name__ == "__main__":
    main()
