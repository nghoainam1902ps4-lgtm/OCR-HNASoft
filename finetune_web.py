"""Trang web "Huấn luyện Tesseract": giao diện cho các lệnh của finetune/ft.py.

Mỗi thao tác nặng (nhập, sinh, cắt, chuẩn bị, huấn luyện, đo, xuất, chấm benchmark) chạy
`python finetune/ft.py ...` thành một tiến trình con, mỗi lúc chỉ một việc; đầu ra được
giữ lại để trang web hiển thị trực tiếp. Xem/sửa/xoá từng mẫu dữ liệu thì làm thẳng trên file.
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import threading
import time
import uuid
import zipfile
from pathlib import Path
from typing import List, Optional

from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse
from pydantic import BaseModel

ROOT = Path(__file__).resolve().parent
FT_DIR = ROOT / "finetune"
FT_SCRIPT = FT_DIR / "ft.py"
BENCH_SCRIPT = ROOT / "benchmark" / "run_benchmark.py"
sys.path.insert(0, str(FT_DIR))
import ft  # noqa: E402  (finetune/ft.py: hằng số, tên phông, kiểm tra tên)

UPLOAD_DIR = FT_DIR / "uploads"      # file người dùng tải lên trang này
TRASH_DIR = FT_DIR / "trash"         # mẫu / bộ dữ liệu / model bị xoá được chuyển vào đây, không xoá hẳn
TESSDATA_BEST = ROOT / "models" / "tessdata_best"
MAX_LINES = 4000
CKPT_RE = re.compile(r"^(.+)_(\d+(?:\.\d+)?)_(\d+)_(\d+)\.checkpoint$")
ITER_RE = re.compile(r"At iteration (\d+)/(\d+)/(\d+).*?BCER train=([\d.]+)%")
SUGGEST_RE = re.compile(r"ft\.py train --iterations (\d+)")

router = APIRouter(prefix="/api/ft")


def available() -> tuple[bool, str]:
    if not FT_SCRIPT.is_file():
        return False, "Bản cài này không có phần huấn luyện (thư mục finetune)."
    try:
        ft.tool("lstmtraining")
    except SystemExit as exc:
        return False, str(exc)
    return True, ""


def check_name(name: str, what: str = "Tên") -> str:
    name = (name or "").strip()
    if not ft.NAME_RE.fullmatch(name):
        raise HTTPException(400, f"{what} '{name}' không hợp lệ: chỉ dùng chữ không dấu, số, '_' và '-' (tối đa 40 ký tự).")
    return name


def check_model_name(name: str) -> str:
    name = check_name(name, "Tên model")
    if name == ft.BASE_LANG:
        raise HTTPException(400, f"Không đặt tên model là '{ft.BASE_LANG}' – sẽ ghi đè model gốc.")
    return name


# ----------------------------------------------------------------------------
# Tiến trình chạy lệnh (mỗi lúc một việc)
# ----------------------------------------------------------------------------
class Task:
    def __init__(self, kind: str, title: str, argv: list[str], target: Optional[int] = None, after=None):
        self.id = uuid.uuid4().hex[:10]
        self.kind, self.title, self.argv, self.target, self.after = kind, title, argv, target, after
        self.lines: list[str] = []
        self.dropped = 0              # số dòng đầu đã bỏ khi nhật ký quá dài
        self.status = "running"       # running | done | error | cancelled
        self.code: Optional[int] = None
        self.started = time.time()
        self.finished: Optional[float] = None
        self.cancelled = False
        self.iteration = 0
        self.bcer: Optional[float] = None
        self.proc: Optional[subprocess.Popen] = None

    def add(self, line: str):
        self.lines.append(line)
        if len(self.lines) > MAX_LINES:
            cut = len(self.lines) - MAX_LINES
            del self.lines[:cut]
            self.dropped += cut
        m = ITER_RE.search(line)
        if m:
            self.iteration = int(m.group(2))
            self.bcer = float(m.group(4))

    def to_dict(self, since: int = 0) -> dict:
        start = max(0, since - self.dropped)
        return {
            "id": self.id, "kind": self.kind, "title": self.title, "status": self.status, "code": self.code,
            "elapsed": round((self.finished or time.time()) - self.started, 1),
            "iteration": self.iteration, "target": self.target, "bcer": self.bcer,
            "lines": self.lines[start:], "next": self.dropped + len(self.lines),
        }


_task: Optional[Task] = None
_lock = threading.Lock()


def _run(task: Task):
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
    try:
        task.proc = subprocess.Popen(
            [sys.executable, "-u"] + task.argv, cwd=str(ROOT), env=env,
            stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        for raw in task.proc.stdout:
            task.add(raw.decode("utf-8", "replace").rstrip("\r\n"))
        task.code = task.proc.wait()
    except Exception as exc:  # noqa: BLE001
        task.add(f"LOI: {exc}")
        task.code = -1
    if task.cancelled:
        task.status = "cancelled"
        task.add("— Đã dừng theo yêu cầu.")
    else:
        task.status = "done" if task.code == 0 else "error"
    if task.after:
        try:
            task.after(task)
        except Exception:  # noqa: BLE001
            pass
    task.finished = time.time()


def start(kind: str, title: str, args: list[str], script: Path = FT_SCRIPT, target=None, after=None) -> dict:
    global _task
    ok, why = available()
    if not ok:
        raise HTTPException(400, why)
    with _lock:
        if _task and _task.status == "running":
            raise HTTPException(409, f"Đang chạy: {_task.title}. Chờ xong hoặc bấm Dừng.")
        _task = Task(kind, title, [str(script)] + [str(a) for a in args], target, after)
        _task.add("> " + " ".join([script.name] + [str(a) for a in args]))
        threading.Thread(target=_run, args=(_task,), daemon=True).start()
        return _task.to_dict()


@router.get("/task")
def get_task(since: int = 0):
    return _task.to_dict(since) if _task else None


@router.post("/task/cancel")
def cancel_task():
    if not _task or _task.status != "running" or not _task.proc:
        return {"ok": False}
    _task.cancelled = True
    # ft.py train chạy lstmtraining.exe là tiến trình con: phải dừng cả cây tiến trình
    subprocess.run(["taskkill", "/T", "/F", "/PID", str(_task.proc.pid)], capture_output=True,
                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return {"ok": True}


# ----------------------------------------------------------------------------
# Tổng quan
# ----------------------------------------------------------------------------
def _datasets() -> list[dict]:
    out = []
    if ft.DATA_DIR.is_dir():
        for d in sorted(ft.DATA_DIR.iterdir()):
            if d.is_dir():
                out.append({"name": d.name, "count": sum(1 for _ in d.rglob("*.gt.txt"))})
    return out


def _checkpoints() -> list[dict]:
    found: dict[str, dict] = {}
    if ft.CKPT_DIR.is_dir():
        for f in ft.CKPT_DIR.iterdir():
            m = CKPT_RE.match(f.name)
            if m:
                c = found.setdefault(m.group(1), {"name": m.group(1), "iteration": 0, "best_bcer": None})
                c["iteration"] = max(c["iteration"], int(m.group(4)))
                bcer = float(m.group(2))
                c["best_bcer"] = bcer if c["best_bcer"] is None else min(c["best_bcer"], bcer)
        for f in ft.CKPT_DIR.glob("*_checkpoint"):
            name = f.name[: -len("_checkpoint")]
            c = found.setdefault(name, {"name": name, "iteration": 0, "best_bcer": None})
            c["updated"] = f.stat().st_mtime
            c["source"] = ft.source_of(name)
    # Vòng cuối cùng thật sự (file "model tốt nhất" chỉ ghi ở các vòng lỗi giảm): đọc từ nhật ký huấn luyện
    if ft.TRAIN_LOG.is_file():
        current = None
        for line in ft.TRAIN_LOG.read_text(encoding="utf-8", errors="replace").split("\n"):
            if line.startswith("=== "):
                m = re.search(r"--model_output \S*?/checkpoints/(\S+)", line)
                current = m.group(1) if m else None
                if current in found and f"checkpoints/{current}_checkpoint " not in line:
                    found[current]["iteration"] = 0     # lần này bắt đầu mới (từ model gốc hoặc model khác)
            elif current in found:
                m = ITER_RE.search(line)
                if m:
                    found[current]["iteration"] = int(m.group(2))
    return sorted((c for c in found.values() if "updated" in c), key=lambda c: -c["updated"])


def _models() -> list[dict]:
    if not TESSDATA_BEST.is_dir():
        return []
    return [
        {"name": p.stem, "size_mb": round(p.stat().st_size / 1048576, 1), "updated": p.stat().st_mtime,
         "base": p.stem == ft.BASE_LANG}
        for p in sorted(TESSDATA_BEST.glob("*.traineddata"), key=lambda p: (p.stem != ft.BASE_LANG, p.stem))
    ]


def _lists() -> dict:
    def count(p: Path) -> int:
        return sum(1 for l in p.read_text(encoding="utf-8").split("\n") if l.strip()) if p.is_file() else 0

    datasets = set()
    if ft.LIST_TRAIN.is_file():
        for l in ft.LIST_TRAIN.read_text(encoding="utf-8").split("\n") + ft.LIST_EVAL.read_text(encoding="utf-8").split("\n"):
            parts = l.strip().split("/")
            if len(parts) > 3:
                datasets.add(parts[2])
    stamp = ft.LIST_TRAIN.stat().st_mtime if ft.LIST_TRAIN.is_file() else None
    # dữ liệu sửa sau lần chuẩn bị gần nhất thì cần chuẩn bị lại
    stale = bool(stamp) and any(
        f.stat().st_mtime > stamp for d in datasets if (ft.DATA_DIR / d).is_dir() for f in (ft.DATA_DIR / d).iterdir()
        if f.name != ft.REVIEW_NAME   # kết quả so với OCR không phải dữ liệu huấn luyện
    )
    return {"train": count(ft.LIST_TRAIN), "eval": count(ft.LIST_EVAL), "datasets": sorted(datasets),
            "updated": stamp, "stale": stale}


@router.get("/overview")
def overview():
    ok, why = available()
    return {
        "available": ok, "reason": why,
        "datasets": _datasets(), "checkpoints": _checkpoints(), "models": _models(), "lists": _lists(),
        "fonts": list(ft.FONTS), "base": ft.BASE_LANG,
        # model có thể làm điểm xuất phát: model gốc, model đang/đã huấn luyện, model đã xuất
        "sources": list(dict.fromkeys([ft.BASE_LANG] + [c["name"] for c in _checkpoints()]
                                      + [m["name"] for m in _models()])),
        "task": _task.to_dict(10**9) if _task else None,   # chỉ trạng thái, không kèm nhật ký
    }


# ----------------------------------------------------------------------------
# Thêm dữ liệu
# ----------------------------------------------------------------------------
def _safe_extract(zf: zipfile.ZipFile, dest: Path):
    dest = dest.resolve()
    for info in zf.infolist():
        target = (dest / info.filename).resolve()
        if dest not in target.parents and target != dest:
            raise HTTPException(400, f"File zip có đường dẫn không an toàn: {info.filename}")
    zf.extractall(dest)


def _import_args(source: Path, name: str, append: bool, root: str = "") -> list:
    args = ["import", source, "--name", name]
    if append:
        args.append("--append")
    if root.strip():
        args += ["--root", root.strip()]
    return args


@router.post("/import/path")
def import_path(source: str = Form(...), name: str = Form(...), append: bool = Form(False), root: str = Form("")):
    name = check_name(name, "Tên bộ dữ liệu")
    src = Path(source.strip().strip('"'))
    if not src.exists():
        raise HTTPException(400, f"Không thấy '{src}' trên máy này.")
    return start("import", f"Nhập dataset vào bộ '{name}'", _import_args(src, name, append, root))


@router.post("/import/zip")
async def import_zip(file: UploadFile = File(...), name: str = Form(...), append: bool = Form(False),
                     label: str = Form("")):
    name = check_name(name, "Tên bộ dữ liệu")
    if not (file.filename or "").lower().endswith(".zip"):
        raise HTTPException(400, "Chỉ nhận file .zip")
    dest = UPLOAD_DIR / f"zip_{time.strftime('%Y%m%d_%H%M%S')}_{name}"
    dest.mkdir(parents=True, exist_ok=True)
    zpath = dest.with_suffix(".zip")
    zpath.write_bytes(await file.read())
    try:
        with zipfile.ZipFile(zpath) as zf:
            _safe_extract(zf, dest)
    except zipfile.BadZipFile:
        raise HTTPException(400, "File zip hỏng hoặc không phải zip.") from None
    finally:
        zpath.unlink(missing_ok=True)
    source = dest
    if label.strip():   # zip chứa file nhãn: tìm theo tên
        hits = [p for p in dest.rglob("*") if p.name.lower() == label.strip().lower()]
        if not hits:
            raise HTTPException(400, f"Trong zip không có file '{label}'.")
        source = hits[0]
    else:               # tự nhận: zip chỉ có một file nhãn và không có cặp ảnh + .txt thì dùng file nhãn đó
        labels = [p for p in dest.rglob("*") if p.suffix.lower() in (".tsv", ".csv", ".jsonl", ".json")]
        sidecars = [p for p in dest.rglob("*.txt")]
        if len(labels) == 1 and not sidecars:
            source = labels[0]
    return start("import", f"Nhập file zip vào bộ '{name}'", _import_args(source, name, append))


@router.post("/cut")
async def cut(files: List[UploadFile] = File(...), name: str = Form(...), psm: int = Form(3)):
    name = check_name(name, "Tên bộ dữ liệu")
    dest = UPLOAD_DIR / f"cut_{time.strftime('%Y%m%d_%H%M%S')}"
    dest.mkdir(parents=True, exist_ok=True)
    paths = []
    for i, up in enumerate(files):
        ext = Path(up.filename or "").suffix.lower()
        if ext not in {".pdf"} | ft.IMPORT_IMAGE_EXTS:
            raise HTTPException(400, f"Không hỗ trợ '{up.filename}'. Chỉ nhận PDF và ảnh.")
        stem = re.sub(r"[^0-9A-Za-z_-]+", "_", Path(up.filename or f"file{i}").stem)[:40] or f"file{i}"
        p = dest / f"{stem}{ext}"
        p.write_bytes(await up.read())
        paths.append(p)
    return start("cut", f"Cắt dòng vào bộ '{name}'", ["cut", *paths, "--name", name, "--psm", int(psm)])


class SynthReq(BaseModel):
    name: str
    count: int = 2000
    fonts: List[str] = []
    upper: float = 0.15
    clean: bool = False
    seed: int = 1


@router.post("/synth")
def synth(req: SynthReq):
    name = check_name(req.name, "Tên bộ dữ liệu")
    bad = [f for f in req.fonts if f not in ft.FONTS]
    if bad:
        raise HTTPException(400, "Không có phông: " + ", ".join(bad))
    count = min(max(int(req.count), 10), 50000)
    args = ["synth", "--name", name, "--count", count, "--upper", min(max(req.upper, 0), 1), "--seed", int(req.seed)]
    if req.fonts:
        args += ["--fonts", *req.fonts]
    if req.clean:
        args.append("--clean")
    return start("synth", f"Sinh {count} dòng vào bộ '{name}'", args)


# ----------------------------------------------------------------------------
# Xem / sửa / xoá mẫu
# ----------------------------------------------------------------------------
def _dataset_dir(name: str) -> Path:
    d = ft.DATA_DIR / check_name(name, "Tên bộ dữ liệu")
    if not d.is_dir():
        raise HTTPException(404, f"Không có bộ dữ liệu '{name}'.")
    return d


def _samples(d: Path) -> list[Path]:
    """Ảnh có file đáp án đi kèm, theo thứ tự tên."""
    return [p for p in sorted(d.rglob("*")) if p.suffix.lower() in ft.TRAIN_IMAGE_EXTS
            and p.with_name(p.stem + ".gt.txt").is_file()]


def _sample(d: Path, rel: str) -> Path:
    p = (d / rel).resolve()
    if d.resolve() not in p.parents or not p.is_file() or p.suffix.lower() not in ft.TRAIN_IMAGE_EXTS:
        raise HTTPException(404, "Không thấy mẫu này.")
    return p


@router.get("/datasets/{name}/samples")
def list_samples(name: str, offset: int = 0, limit: int = 50, q: str = "", bad: bool = False, ocr: bool = False):
    d = _dataset_dir(name)
    known = ft.charset() if bad else None
    q = ft.clean_text(q).lower() if q else ""
    model, review = ft.read_review(d)
    items = []
    for img in _samples(d):
        text = img.with_name(img.stem + ".gt.txt").read_text(encoding="utf-8").rstrip("\r\n")
        if q and q not in ft.clean_text(text).lower() and q not in img.stem.lower():
            continue
        if bad and not ft.unknown_chars(ft.clean_text(text), known):
            continue
        rv = review.get(img.relative_to(d).as_posix())
        if ocr and not (rv and rv[0] > 0):
            continue
        items.append((img, text, rv))
    if ocr:   # dòng lệch nhiều nhất lên trước
        items.sort(key=lambda it: -it[2][0])
    page = items[max(0, offset): max(0, offset) + min(max(limit, 1), 200)]
    out = []
    for img, text, rv in page:
        item = {"id": img.relative_to(d).as_posix(), "text": text}
        if rv:
            item["ocr"], item["err"] = rv[1], rv[0]
        out.append(item)
    return {"total": len(items), "items": out, "review": {"model": model, "lines": len(review)} if review else None}


class ReviewReq(BaseModel):
    model: str = ""


@router.post("/datasets/{name}/review")
def review_dataset(name: str, req: ReviewReq):
    d = _dataset_dir(name)
    args = ["review", "--name", d.name]
    if req.model.strip():
        args += ["--model", check_name(req.model, "Tên model")]
    return start("review", f"So bộ '{d.name}' với chữ OCR đọc được", args)


@router.get("/datasets/{name}/image")
def sample_image(name: str, id: str):
    return FileResponse(_sample(_dataset_dir(name), id), headers={"Cache-Control": "no-store"})


class TextReq(BaseModel):
    text: str


@router.put("/datasets/{name}/samples")
def save_sample(name: str, id: str, req: TextReq):
    img = _sample(_dataset_dir(name), id)
    text = req.text.replace("\r", " ").replace("\n", " ").strip()
    if not text:
        raise HTTPException(400, "Đáp án rỗng. Muốn bỏ mẫu này thì bấm Xoá.")
    img.with_name(img.stem + ".gt.txt").write_text(text + "\n", encoding="utf-8")
    bad = ft.unknown_chars(ft.clean_text(text), ft.charset())
    d = _dataset_dir(name)
    model, review = ft.read_review(d)
    key = img.relative_to(d).as_posix()
    err = None
    if key in review:   # cập nhật độ lệch với chữ OCR cho đáp án mới
        err = ft.line_error(ft.clean_text(text), review[key][1])
        review[key] = (err, review[key][1])
        ft.write_review(d, model, review)
    return {"ok": True, "unknown": bad, "err": err}


def _to_trash(paths: list[Path], sub: str):
    dest = TRASH_DIR / sub
    dest.mkdir(parents=True, exist_ok=True)
    for p in paths:
        if p.exists():
            shutil.move(str(p), str(dest / p.name))


@router.delete("/datasets/{name}/samples")
def delete_sample(name: str, id: str):
    d = _dataset_dir(name)
    img = _sample(d, id)
    _to_trash([img, img.with_name(img.stem + ".gt.txt"), img.with_suffix(".box")], f"mau_{name}")
    return {"ok": True}


@router.delete("/datasets/{name}")
def delete_dataset(name: str):
    d = _dataset_dir(name)
    if _task and _task.status == "running":
        raise HTTPException(409, "Đang có việc chạy, chờ xong rồi xoá.")
    TRASH_DIR.mkdir(parents=True, exist_ok=True)
    shutil.move(str(d), str(TRASH_DIR / f"bo_{name}_{time.strftime('%Y%m%d_%H%M%S')}"))
    return {"ok": True}


# ----------------------------------------------------------------------------
# Chuẩn bị, huấn luyện, đo, xuất, benchmark
# ----------------------------------------------------------------------------
class LstmfReq(BaseModel):
    datasets: List[str] = []


@router.post("/lstmf")
def lstmf(req: LstmfReq):
    names = [check_name(n, "Tên bộ dữ liệu") for n in req.datasets]
    if not names:
        raise HTTPException(400, "Chọn ít nhất một bộ dữ liệu.")
    for n in names:
        _dataset_dir(n)
    return start("lstmf", "Chuẩn bị dữ liệu huấn luyện", ["lstmf", "--data", *names])


class TrainReq(BaseModel):
    name: str
    iterations: int
    lr: float = 0.0001
    fresh: bool = False
    source: str = "vie"   # model mới bắt đầu học từ model này


@router.post("/train")
def train(req: TrainReq):
    name = check_model_name(req.name)
    source = check_name(req.source or ft.BASE_LANG, "Model nguồn")
    if source == name:
        raise HTTPException(400, f"Muốn học tiếp '{name}' thì giữ tên đó và nhập số vòng lớn hơn; ô “Học từ model” để vie.")
    if not ft.LIST_TRAIN.is_file():
        raise HTTPException(400, "Chưa chuẩn bị dữ liệu (bước 2).")
    iterations = min(max(int(req.iterations), 100), 200000)
    args = ["train", "--name", name, "--iterations", iterations, "--lr", float(req.lr)]
    if source != ft.BASE_LANG:
        args += ["--from", source]
    if req.fresh:
        args.append("--fresh")
    resume = ft.last_checkpoint(name).is_file() and not req.fresh
    title = (f"Học tiếp '{name}' tới vòng {iterations}" if resume
             else f"Huấn luyện '{name}' (từ {ft.BASE_LANG if source == ft.BASE_LANG else source}) tới vòng {iterations}")
    return start("train", title, args, target=iterations)


class NameReq(BaseModel):
    name: str


@router.post("/eval")
def evaluate(req: NameReq):
    name = check_model_name(req.name)
    if not ft.LIST_EVAL.is_file():
        raise HTTPException(400, "Chưa chuẩn bị dữ liệu (bước 2).")
    return start("eval", f"Đo '{name}' trên tập kiểm tra", ["eval", "--name", name])


@router.post("/export")
def export(req: NameReq):
    name = check_model_name(req.name)
    if not ft.last_checkpoint(name).is_file():
        raise HTTPException(400, f"Chưa huấn luyện model '{name}'.")
    return start("export", f"Xuất model '{name}'", ["export", "--name", name])


@router.post("/benchmark")
def benchmark(req: NameReq):
    name = check_model_name(req.name)
    if not (TESSDATA_BEST / f"{name}.traineddata").is_file():
        raise HTTPException(400, f"Chưa xuất model '{name}' (bước 4).")
    return start("benchmark", f"Chấm benchmark 14 ảnh: vie và '{name}'",
                 # --fresh: model cùng tên có thể vừa được huấn luyện lại, không dùng kết quả cũ
                 ["--engines", "tesseract", "tesseract_ft", "--ft-model", name, "--fresh"], script=BENCH_SCRIPT)


@router.delete("/models/{name}")
def delete_model(name: str):
    name = check_model_name(name)
    p = TESSDATA_BEST / f"{name}.traineddata"
    if not p.is_file():
        raise HTTPException(404, f"Không có model '{name}'.")
    _to_trash([p], "models")
    return {"ok": True}
