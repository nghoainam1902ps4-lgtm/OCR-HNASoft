"""Dựng bộ cài đặt (một file Setup .exe) cho app OCR tiếng Việt.

    .venv\\Scripts\\python.exe installer\\build_installer.py            gom file + tạo dist\\OCR-TiengViet.zip
    .venv\\Scripts\\python.exe installer\\build_installer.py --setup    như trên, thêm biên dịch Setup .exe (Inno Setup)
    .venv\\Scripts\\python.exe installer\\build_installer.py --stage    chỉ gom file vào build\\stage
    .venv\\Scripts\\python.exe installer\\build_installer.py --portable thêm bản chạy thử build\\portable
    .venv\\Scripts\\python.exe installer\\build_installer.py --refresh-finetune
                         trước khi dựng, xuất lại model fine-tune nếu checkpoint mới hơn file .traineddata
    .venv\\Scripts\\python.exe installer\\build_installer.py --test
                         chạy thử bản portable bằng Python của bộ cài (installer\\kiem_tra_ban_cai.py)
                         trước khi biên dịch; lỗi thì dừng
    (tao_bo_cai.bat ở thư mục gốc chạy: --refresh-finetune --test)

Bộ cài chứa app, Python và Tesseract, nên cài không cần mạng và dùng Tesseract được ngay.
Vintern (thư viện PyTorch/transformers ~240 MB + model 3,5 GB) được tải từ trong app (nút «Tải Vintern»):
lúc build, script ghi danh sách wheel đúng phiên bản đang cài trong .venv vào app\\vintern_wheels.json
(lưu đệm ở installer\\vintern_wheels.json), app tải theo danh sách đó (xem vintern_libs.py).
Các phần được gom vào build\\stage:

    app\\         mã nguồn app, giao diện, file mẫu, vintern_wheels.json
    runtime\\     Python (bản python.org có chữ ký số) đã lược bớt phần không dùng
    sp-core\\     thư viện dùng chung (FastAPI, PyMuPDF, python-docx, Pillow, certifi)
    tesseract\\   tesseract.exe và các DLL
    tessdata\\    dữ liệu huấn luyện .traineddata của Tesseract
"""
from __future__ import annotations

import fnmatch
import os
import shutil
import subprocess
import sys
from importlib import metadata
from pathlib import Path
from typing import Optional

from packaging.requirements import Requirement
from packaging.utils import canonicalize_name

ROOT = Path(__file__).resolve().parent.parent
BUILD = ROOT / "build"
STAGE = BUILD / "stage"
DIST = ROOT / "dist"
ISS = Path(__file__).with_name("ocr_tieng_viet.iss")

APP_FILES = [
    "app.py", "docx_export.py", "xlsx_export.py", "download_model.py", "ocr_engine.py", "tesseract_engine.py", "vintern_libs.py",
    "bang_bieu.py",                            # dựng lại bảng kẻ khung
    "nd30_docx.py", "kieu_van_ban.py",         # xuất Word căn chỉnh theo kiểu văn bản (NĐ 30, Đảng, Đoàn, …)
    "spell_correct.py", "chinhta_worker.py",   # sửa chính tả (ChinhtaAI không kèm; thiếu thì tuỳ chọn bị tắt)
    "run_app.bat", "tai_model.bat", "README.md", "requirements.txt",
]
APP_DIRS = ["static", "samples", "dictionaries", "kieu_van_ban"]
UNINSTALL_FILES = ["go_cai_dat.bat", "go_cai_dat.py"]

# certifi: bộ chứng chỉ gốc để tải model qua HTTPS trên máy có ít chứng chỉ gốc (máy mới, Windows Sandbox)
CORE_ROOTS = ["fastapi", "uvicorn", "python-multipart", "pymupdf", "python-docx", "pillow", "certifi"]
# PyMuPDF 2.x khai báo phụ thuộc vào bộ phân tích bố cục (pymupdf-layout, onnxruntime, numpy... ~110 MB)
# nhưng app chỉ dùng phần render trang PDF, phần đó không cần các gói này.
NO_DEPS = {"pymupdf"}
VINTERN_ROOTS = [
    "torch", "torchvision", "transformers", "numpy", "huggingface_hub",
    "accelerate", "timm", "einops", "safetensors",
]
# Gói mà thư viện Vintern cần nhưng danh sách wheel (vintern_wheels.json) KHÔNG có, vì danh sách = gói của Vintern
# trừ đi gói đã nằm trong sp-core lúc lập. Danh sách được lưu đệm và dùng lại, nên sp-core mà bớt các gói này thì
# «Tải Vintern» tải xong vẫn không chạy (requests -> import certifi). check_vintern_needs_core() kiểm tra mỗi lần dựng.
VINTERN_NEEDS_CORE = {
    "requests": ["certifi", "idna"],
    "torch": ["typing-extensions"],
    "huggingface-hub": ["typing-extensions"],
}

# Phần của Python không cần khi chạy app
RUNTIME_SKIP_DIRS = {
    "Doc", "Tools", "tcl", "include", "libs", "Scripts", "__pycache__",
    "Lib/test", "Lib/idlelib", "Lib/tkinter", "Lib/turtledemo", "Lib/ensurepip",
    "Lib/venv", "Lib/lib2to3", "Lib/site-packages",
}
RUNTIME_SKIP_FILES = ["tcl*.dll", "tk*.dll", "_tkinter.pyd", "NEWS.txt", "*.pyc"]

# Dữ liệu Tesseract đóng vào bộ cài: vie (gốc, tessdata_best) và vie_agri (fine-tune văn bản Agribank).
# Không kèm vie_ft vì trên PDF scan thật nó kém hơn cả vie.
TESSDATA_BUNDLE = ["vie", "vie_agri", "vie_agri150"]

VC_RUNTIME_DLLS = ["msvcp140.dll", "msvcp140_1.dll", "msvcp140_2.dll"]

# File của thư viện không cần lúc chạy app
PACKAGE_SKIP = [
    "torch/lib/*.lib", "torch/include/*", "torch/share/*",  # chỉ dùng khi biên dịch C++ (*.lib ~770 MB)
    "torch/bin/*",                                          # protoc.exe và bản sao DLL đã có trong torch/lib
    "pymupdf/layout/*", "pymupdf/mupdf-devel/*",            # bộ phân tích bố cục (model ONNX, 50 MB) và file .h/.lib;
                                                            # app chỉ dùng phần render trang PDF
    "*/tests/*", "*/test/*",                                # bộ kiểm thử của numpy, sympy...
    "*.pyi", "*.pyc", "*/__pycache__/*",
]

# Tesseract của UB Mannheim kèm cả DLL cho công cụ huấn luyện (ICU, pango, cairo... ~44 MB).
# Chỉ giữ các DLL mà tesseract.exe thật sự nạp (dò theo bảng import của file PE).
TESSERACT_ROOTS = ["tesseract.exe"]

FINETUNE_DIR = ROOT / "finetune"
CHECKPOINT_DIR = FINETUNE_DIR / "work" / "checkpoints"


def log(*args):
    print(*args, flush=True)


def size_mb(path: Path) -> float:
    return sum(f.stat().st_size for f in path.rglob("*") if f.is_file()) / 1048576


def closure(roots: list[str], required: bool = False) -> dict[str, metadata.Distribution]:
    """Các gói trong roots cùng toàn bộ gói mà chúng phụ thuộc (đang cài trong .venv).

    required=True (thư viện dùng chung, đóng thẳng vào bản cài): thiếu gói nào trong .venv thì dừng, vì bỏ qua là
    bản cài thiếu thư viện mà lúc dựng không ai thấy. required=False (thư viện Vintern): chỉ cảnh báo, vì .venv của
    máy chỉ dùng Tesseract không cài torch/transformers và khi đó dùng danh sách wheel đã lưu."""
    found: dict[str, metadata.Distribution] = {}
    missing: dict[str, str] = {}   # gói thiếu -> gói cần nó
    stack = [(r, "") for r in roots]
    while stack:
        raw, needed_by = stack.pop()
        name = canonicalize_name(raw)
        if name in found or name in missing:
            continue
        try:
            dist = metadata.distribution(name)
        except metadata.PackageNotFoundError:
            if required:
                missing[name] = needed_by
            else:
                log(f"  [canh bao] khong thay goi '{name}' trong .venv - bo qua")
            continue
        found[name] = dist
        if name in NO_DEPS:
            continue
        for spec in dist.requires or []:
            req = Requirement(spec)
            if req.marker is None or req.marker.evaluate({"extra": ""}):
                stack.append((req.name, name))
    if missing:
        names = sorted(missing)
        detail = ", ".join(n + (f" (can cho {missing[n]})" if missing[n] else "") for n in names)
        raise SystemExit(
            f"[LOI] .venv thieu goi cua thu vien dung chung (sp-core): {detail}\n"
            "      Khong dong goi: ban cai se thieu thu vien nay. Cai vao .venv roi chay lai:\n"
            "        .venv\\Scripts\\python.exe -m pip install -r requirements.txt\n"
            f"      (hoac chi goi thieu:  .venv\\Scripts\\python.exe -m pip install {' '.join(names)})")
    return found


def check_vintern_needs_core(manifest: Path, core: dict[str, metadata.Distribution]) -> None:
    """Dừng nếu danh sách wheel của Vintern cần một gói mà cả danh sách lẫn sp-core đều không có.

    Chỉ kiểm tra các cặp ghi trong VINTERN_NEEDS_CORE (vd có requests thì sp-core phải có certifi), không đọc lại
    phụ thuộc của từng wheel: máy dựng thường không cài thư viện Vintern nên không có metadata để đọc. Gói mới của
    Vintern mà cần thêm gói trong sp-core thì thêm vào VINTERN_NEEDS_CORE."""
    import json

    wheels = {canonicalize_name(w["name"]) for w in json.loads(manifest.read_text(encoding="utf-8"))["wheels"]}
    have = wheels | set(core)
    lacking = sorted({f"{need} (can cho {pkg})" for pkg, needs in VINTERN_NEEDS_CORE.items() if pkg in wheels
                      for need in map(canonicalize_name, needs) if need not in have})
    if lacking:
        raise SystemExit(
            f"[LOI] {manifest.name} can goi khong co trong danh sach wheel lan sp-core: {', '.join(lacking)}\n"
            "      «Tai Vintern» se tai xong roi loi. Them goi do vao CORE_ROOTS / requirements.txt va cai vao .venv.")


def _fetch(url: str, method: str = "GET"):
    import urllib.request

    sys.path.insert(0, str(ROOT))
    from tesseract_engine import _ssl_context

    req = urllib.request.Request(url, method=method, headers={"User-Agent": "ocr-tieng-viet-build"})
    return urllib.request.build_opener(urllib.request.HTTPSHandler(context=_ssl_context())).open(req, timeout=60)


def _best_wheel(candidates: list[dict]) -> Optional[dict]:
    """Wheel hợp với Python đang chạy (cùng bản 3.11 64-bit với runtime của bộ cài), ưu tiên tag cụ thể nhất."""
    from packaging.tags import sys_tags
    from packaging.utils import parse_wheel_filename

    rank = {str(t): i for i, t in enumerate(sys_tags())}
    best, best_rank = None, None
    for c in candidates:
        if not c["filename"].endswith(".whl"):
            continue
        tags = parse_wheel_filename(c["filename"])[3]
        r = min((rank[str(t)] for t in tags if str(t) in rank), default=None)
        if r is not None and (best_rank is None or r < best_rank):
            best, best_rank = c, r
    return best


def _wheel_for(dist: metadata.Distribution) -> dict:
    import json
    import re
    from urllib.parse import unquote, urljoin

    name, version = canonicalize_name(dist.metadata["Name"]), dist.version
    if "+" in version:  # bản riêng của PyTorch (vd 2.5.1+cpu) chỉ có trên download.pytorch.org
        index = f"https://download.pytorch.org/whl/{version.split('+', 1)[1]}/{name}/"
        html = _fetch(index).read().decode()
        cands = []
        for href in re.findall(r'href="([^"]+)"', html):
            url, _, frag = href.partition("#sha256=")
            filename = unquote(url.rsplit("/", 1)[-1])
            if filename.startswith(f"{name.replace('-', '_')}-{version}-"):
                cands.append({"filename": filename, "url": urljoin(index, url), "sha256": frag})
        best = _best_wheel(cands)
        if best:
            best["size"] = int(_fetch(best["url"], "HEAD").headers["Content-Length"])
    else:
        data = json.load(_fetch(f"https://pypi.org/pypi/{name}/{version}/json"))
        cands = [{"filename": u["filename"], "url": u["url"], "sha256": u["digests"]["sha256"], "size": u["size"]}
                 for u in data["urls"] if u["packagetype"] == "bdist_wheel"]
        best = _best_wheel(cands)
    if not best or not best.get("sha256"):
        raise SystemExit(f"Khong tim thay wheel cho {name}=={version} (Python {sys.version_info[:2]}, Windows 64-bit).")
    return {"name": name, "version": version, **best}


def write_vintern_manifest(dists: dict[str, metadata.Distribution], dest: Path) -> None:
    """Danh sách wheel để app tải thư viện Vintern. Lưu đệm ở installer\\vintern_wheels.json,
    chỉ hỏi lại PyPI khi danh sách gói/phiên bản trong .venv thay đổi."""
    import json

    cache = Path(__file__).with_name("vintern_wheels.json")
    missing = [r for r in VINTERN_ROOTS if canonicalize_name(r) not in dists]
    if missing and cache.is_file():
        # .venv không cài đủ thư viện Vintern (máy chỉ dùng Tesseract): giữ nguyên danh sách đã lưu, nếu dựng lại
        # từ .venv thì danh sách thiếu torch/transformers… và nút «Tải Vintern» sẽ tải thiếu thư viện
        log(f"  [chu y] .venv thieu {', '.join(missing)} - dung nguyen danh sach da luu {cache.name}")
        shutil.copy2(cache, dest)
        return
    want = {name: d.version for name, d in dists.items()}
    data = None
    try:
        old = json.loads(cache.read_text(encoding="utf-8"))
        if {w["name"]: w["version"] for w in old["wheels"]} == want:
            data = old
            log(f"  danh sach wheel: dung ban luu {cache.name} ({len(want)} goi)")
    except (OSError, ValueError, KeyError):
        pass
    if data is None:
        log(f"  hoi PyPI / download.pytorch.org cho {len(want)} goi...")
        wheels = [_wheel_for(dists[name]) for name in sorted(dists)]
        data = {"python": f"{sys.version_info.major}.{sys.version_info.minor}", "wheels": wheels}
    # Đường dẫn tương đối dài nhất sau khi giải nén (app kiểm tra trước khi tải: Windows giới hạn 260 ký tự)
    data["max_rel"] = max(
        (len(rel.as_posix()) for d in dists.values() for rel in d.files or []
         if not rel.as_posix().startswith("..") and not any(fnmatch.fnmatch(rel.as_posix(), p) for p in PACKAGE_SKIP)),
        default=0)
    text = json.dumps(data, indent=1, ensure_ascii=False)
    cache.write_text(text, encoding="utf-8")
    dest.write_text(text, encoding="utf-8")
    log(f"  duong dan tuong doi dai nhat sau khi giai nen: {data['max_rel']} ky tu")


def copy_dists(dists: dict[str, metadata.Distribution], dest: Path) -> None:
    site = Path(next(iter(dists.values())).locate_file("")).resolve()
    for name in sorted(dists):
        for rel in dists[name].files or []:
            rel_posix = rel.as_posix()
            if rel_posix.startswith("..") or any(fnmatch.fnmatch(rel_posix, pat) for pat in PACKAGE_SKIP):
                continue  # ../../Scripts/*.exe và file không cần lúc chạy
            src = site / rel
            if not src.is_file():
                continue
            target = dest / rel
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, target)


def stage_runtime(dest: Path) -> None:
    base = Path(sys.base_prefix)
    if not (base / "python.exe").is_file():
        raise SystemExit(f"Khong thay python.exe trong {base}")

    def ignore(folder: str, names: list[str]) -> set[str]:
        rel = Path(folder).resolve().relative_to(base.resolve()).as_posix()
        skip = set()
        for n in names:
            rel_n = n if rel == "." else f"{rel}/{n}"
            if rel_n in RUNTIME_SKIP_DIRS or n == "__pycache__":
                skip.add(n)
            elif any(fnmatch.fnmatch(n, pat) for pat in RUNTIME_SKIP_FILES):
                skip.add(n)
        return skip

    shutil.copytree(base, dest, ignore=ignore)
    (dest / "Lib" / "site-packages").mkdir(parents=True, exist_ok=True)
    # PyMuPDF và PyTorch cần msvcp140.dll (Visual C++ runtime). Python chỉ kèm vcruntime140*.dll,
    # nên đặt thêm bản có chữ ký Microsoft cạnh python.exe để máy chưa cài VC++ Redistributable vẫn chạy.
    system32 = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32"
    for name in VC_RUNTIME_DLLS:
        if (system32 / name).is_file() and not (dest / name).exists():
            shutil.copy2(system32 / name, dest / name)
        elif not (dest / name).exists():
            log(f"  [canh bao] khong thay {name} trong System32 - may dich can cai VC++ Redistributable")
    # File ._pth: Python chỉ dùng đúng các thư mục này, bỏ qua PYTHONPATH và thư viện cài ở máy người dùng.
    # ".." là thư mục app (nơi có app.py) vì ở chế độ này thư mục của script không tự được thêm vào.
    ver = f"{sys.version_info.major}{sys.version_info.minor}"
    (dest / f"python{ver}._pth").write_text("DLLs\nLib\nLib\\site-packages\n..\nimport site\n", encoding="ascii")


def pe_closure(folder: Path, roots: list[str]) -> set[str]:
    """Tên các file .exe/.dll trong folder mà roots nạp (đệ quy theo bảng import, kể cả delay-load)."""
    try:
        import pefile
    except ImportError:
        log("  cai goi pefile (chi dung luc dong goi)...")
        subprocess.run([sys.executable, "-m", "pip", "install", "-q", "pefile"], check=True)
        import pefile

    local = {f.name.lower(): f for f in folder.iterdir() if f.suffix.lower() in (".exe", ".dll")}
    needed: set[str] = set()
    stack = [r.lower() for r in roots]
    while stack:
        key = stack.pop()
        if key not in local or local[key].name in needed:
            continue  # DLL hệ thống (KERNEL32, msvcrt...) hoặc đã duyệt
        needed.add(local[key].name)
        pe = pefile.PE(str(local[key]), fast_load=True)
        pe.parse_data_directories(directories=[
            pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_IMPORT"],
            pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_DELAY_IMPORT"],
        ])
        for attr in ("DIRECTORY_ENTRY_IMPORT", "DIRECTORY_ENTRY_DELAY_IMPORT"):
            stack.extend(entry.dll.decode().lower() for entry in getattr(pe, attr, []))
        pe.close()
    return needed


def training_running() -> bool:
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq lstmtraining.exe", "/NH"],
                         capture_output=True, text=True).stdout
    return "lstmtraining.exe" in out.lower()


def refresh_finetuned(ask: bool) -> None:
    """Xuất lại model fine-tune trong TESSDATA_BUNDLE nếu checkpoint mới hơn file .traineddata đã xuất."""
    sys.path.insert(0, str(ROOT))
    import tesseract_engine

    stale = []
    for name in TESSDATA_BUNDLE:
        ckpt = CHECKPOINT_DIR / f"{name}_checkpoint"
        dest = tesseract_engine.TESSDATA_DIR / f"{name}.traineddata"
        if name == tesseract_engine.LANG or not ckpt.is_file():
            continue
        if dest.is_file() and dest.stat().st_mtime >= ckpt.stat().st_mtime:
            log(f"  {name}: ban da xuat ({_mtime(dest)}) da moi nhat")
            continue
        stale.append((name, ckpt, dest))
    if not stale:
        return
    if training_running():
        log("  [chu y] Dang co lstmtraining chay (dang huan luyen) - checkpoint co the chua phai ban cuoi.")
        answer = "k"
        if ask:
            try:
                answer = input("  Xuat model tu checkpoint hien tai? C = co, K = dung ban da xuat truoc do [K]: ")
            except EOFError:
                pass
        if answer.strip().lower() != "c":
            for name, _, dest in stale:
                log(f"  {name}: dung ban da xuat ({_mtime(dest) if dest.is_file() else 'CHUA CO'})")
            return
    sys.path.insert(0, str(FINETUNE_DIR))
    import ft

    ft.ensure_base()
    tmp_dir = BUILD / "finetune_export"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    for name, ckpt, dest in stale:
        log(f"  {name}: checkpoint ({_mtime(ckpt)}) moi hon ban da xuat - dang xuat lai...")
        snap = tmp_dir / f"{name}_checkpoint"   # chép ra trước: lstmtraining có thể đang ghi đè file gốc
        out = tmp_dir / f"{name}.traineddata"
        shutil.copy2(ckpt, snap)
        out.unlink(missing_ok=True)
        proc = ft.run("lstmtraining", ["--stop_training", "--continue_from", ft.rel(snap),
                                       "--traineddata", ft.rel(ft.TESSDATA / f"{ft.BASE_LANG}.traineddata"),
                                       "--model_output", ft.rel(out)])
        if proc.returncode != 0 or not out.is_file() or out.stat().st_size < 1_000_000:
            log(f"  [LOI] khong xuat duoc {name}, dung ban cu:\n" + ft.out_text(proc)[-400:])
            continue
        os.replace(out, dest)
        log(f"  {name}: da xuat {dest} ({dest.stat().st_size / 1048576:.1f} MB)")
    shutil.rmtree(tmp_dir, ignore_errors=True)


def _mtime(path: Path) -> str:
    import time

    return time.strftime("%d/%m/%Y %H:%M", time.localtime(path.stat().st_mtime))


def strip_pe_debug(path: Path) -> int:
    """Bỏ các phần .debug_* (thông tin gỡ lỗi DWARF mà bản Tesseract dựng bằng MinGW để sót, ~95 MB trong
    libtesseract-5.dll) ở cuối file PE, như `strip --strip-debug`. Không đụng mã và dữ liệu chạy. Chữ ký số (nếu có, nằm
    sau phần gỡ lỗi) mất hiệu lực khi sửa file nên bỏ luôn – Windows nạp DLL không cần chữ ký. Trả về số byte bớt được;
    0 nếu file không có phần gỡ lỗi hoặc bố cục không như mong đợi (khi đó để nguyên file)."""
    import struct
    data = bytearray(path.read_bytes())
    if data[:2] != b"MZ":
        return 0
    pe = struct.unpack_from("<I", data, 0x3C)[0]
    if data[pe:pe + 4] != b"PE\0\0":
        return 0
    coff = pe + 4
    nsec, = struct.unpack_from("<H", data, coff + 2)
    symptr, nsym = struct.unpack_from("<II", data, coff + 8)
    optsize, = struct.unpack_from("<H", data, coff + 16)
    opt = coff + 20
    if struct.unpack_from("<H", data, opt)[0] != 0x20B:          # chỉ PE32+ (64-bit)
        return 0
    sec_align, = struct.unpack_from("<I", data, opt + 32)
    cert_ptr, cert_size = struct.unpack_from("<II", data, opt + 112 + 4 * 8)   # bảng chứng thư (chữ ký số)
    strtab = symptr + nsym * 18 if symptr else 0
    secs = []
    for i in range(nsec):
        off = opt + optsize + 40 * i
        raw_name = bytes(data[off:off + 8]).rstrip(b"\0")
        name = raw_name.decode("latin-1")
        if name.startswith("/") and strtab:
            k = strtab + int(name[1:])
            name = bytes(data[k:data.index(b"\0", k)]).decode("latin-1")
        vsize, va, rsize, rptr = struct.unpack_from("<IIII", data, off + 8)
        secs.append((off, name, vsize, va, rsize, rptr))
    debug = [s for s in secs if s[1].startswith(".debug")]
    keep = [s for s in secs if not s[1].startswith(".debug")]
    if not debug or secs[:len(keep)] != keep:                    # phần gỡ lỗi phải nằm cuối
        return 0
    end = max(s[5] + s[4] for s in keep)
    if min(s[5] for s in debug) < end or (cert_size and cert_ptr < end):
        return 0
    image = max(s[3] + s[2] for s in keep)
    struct.pack_into("<H", data, coff + 2, len(keep))
    struct.pack_into("<II", data, coff + 8, 0, 0)                # bỏ bảng ký hiệu COFF (nằm sau phần gỡ lỗi)
    struct.pack_into("<I", data, opt + 56, (image + sec_align - 1) // sec_align * sec_align)   # SizeOfImage
    struct.pack_into("<I", data, opt + 64, 0)                    # CheckSum (DLL thường không kiểm tra)
    struct.pack_into("<II", data, opt + 112 + 4 * 8, 0, 0)       # chữ ký số đã mất hiệu lực
    for s in debug:
        data[s[0]:s[0] + 40] = b"\0" * 40
    before = len(data)
    del data[end:]
    path.write_bytes(bytes(data))
    return before - len(data)


def stage_tesseract(dest: Path) -> None:
    sys.path.insert(0, str(ROOT))
    import tesseract_engine

    exe = tesseract_engine.find_tesseract()
    if exe is None:
        raise SystemExit("Chua cai Tesseract tren may dung de dong goi (xem README.md).")
    dest.mkdir(parents=True)
    needed = pe_closure(exe.parent, TESSERACT_ROOTS)
    stripped = 0
    for name in sorted(needed):
        shutil.copy2(exe.parent / name, dest / name)
        stripped += strip_pe_debug(dest / name)
    if stripped:
        log(f"  bo thong tin go loi trong DLL: {stripped / 1048576:.0f} MB")
    skipped = [f for f in exe.parent.glob("*.dll") if f.name not in needed]
    log(f"  giu {len(needed)} file, bo {len(skipped)} DLL chi dung cho cong cu huan luyen "
        f"({sum(f.stat().st_size for f in skipped) / 1048576:.0f} MB)")
    for name in ("LICENSE", "AUTHORS"):  # giấy phép Apache 2.0 yêu cầu kèm theo khi phân phối lại
        if (exe.parent / "doc" / name).is_file():
            shutil.copy2(exe.parent / "doc" / name, dest / f"{name}.txt")


def stage_tessdata(dest: Path) -> None:
    sys.path.insert(0, str(ROOT))
    import tesseract_engine

    if not (tesseract_engine.TESSDATA_DIR / f"{tesseract_engine.LANG}.traineddata").is_file():
        log("  chua co vie.traineddata - dang tai...")
        tesseract_engine.download_tessdata()
    dest.mkdir(parents=True)
    for name in TESSDATA_BUNDLE:
        src = tesseract_engine.TESSDATA_DIR / f"{name}.traineddata"
        if not src.is_file():
            raise SystemExit(f"Khong thay {src}")
        shutil.copy2(src, dest / src.name)
        log(f"  {src.name}  (xuat luc {_mtime(src)})")


def stage_app(dest: Path) -> None:
    dest.mkdir(parents=True)
    for name in APP_FILES:
        shutil.copy2(ROOT / name, dest / name)
    for name in APP_DIRS:
        # kieu_tu_tao.json: kiểu văn bản người dùng tự tạo trên máy này – không đưa vào bộ cài
        shutil.copytree(ROOT / name, dest / name, ignore=shutil.ignore_patterns("__pycache__", "kieu_tu_tao*.json*"))
    for name in UNINSTALL_FILES:  # chỉ có trong bản cài; để ở installer\ vì chạy nhầm trong thư mục mã nguồn sẽ xoá mã nguồn
        shutil.copy2(Path(__file__).with_name(name), dest / name)


def make_icon(path: Path) -> None:
    from PIL import Image, ImageDraw, ImageFont

    size = 256
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle((8, 8, size - 8, size - 8), radius=44, fill=(37, 99, 235, 255))
    draw.rounded_rectangle((52, 150, size - 52, 206), radius=12, fill=(255, 255, 255, 255))
    try:
        font = ImageFont.truetype("arialbd.ttf", 92)
        small = ImageFont.truetype("arialbd.ttf", 34)
    except OSError:
        font = small = ImageFont.load_default()
    draw.text((size / 2, 92), "OCR", font=font, fill="white", anchor="mm")
    draw.text((size / 2, 178), "→ Word", font=small, fill=(37, 99, 235, 255), anchor="mm")
    img.save(path, sizes=[(256, 256), (64, 64), (48, 48), (32, 32), (16, 16)])


def stage() -> None:
    core = closure(CORE_ROOTS, required=True)   # thiếu gói thì dừng ngay ở đây, trước khi xoá build\stage cũ
    if STAGE.exists():
        shutil.rmtree(STAGE)
    STAGE.mkdir(parents=True)

    log("1/5 App...")
    make_icon(ROOT / "static" / "app.ico")
    stage_app(STAGE / "app")

    log("2/5 Python runtime...")
    stage_runtime(STAGE / "runtime")

    log("3/5 Thu vien dung chung...")
    copy_dists(core, STAGE / "sp-core")

    log("4/5 Thu vien cua Vintern (khong dong goi - app tai ve khi bam «Tai Vintern»)...")
    vintern = {k: v for k, v in closure(VINTERN_ROOTS).items() if k not in core}
    write_vintern_manifest(vintern, STAGE / "app" / "vintern_wheels.json")
    check_vintern_needs_core(STAGE / "app" / "vintern_wheels.json", core)

    log("5/5 Tesseract...")
    stage_tesseract(STAGE / "tesseract")
    stage_tessdata(STAGE / "tessdata")

    log("\nDung luong build\\stage:")
    for part in ("app", "runtime", "sp-core", "tesseract", "tessdata"):
        log(f"  {size_mb(STAGE / part):8.0f} MB  {part}")
    log("  goi dung chung:", ", ".join(sorted(core)))
    log("  goi cua Vintern:", ", ".join(sorted(vintern)))


LAUNCHER = "OCR-TiengViet.exe"   # python.exe đổi tên: chữ ký số của Python Software Foundation vẫn hợp lệ

# Chạy khi bấm đúp OCR-TiengViet.exe (khởi động tương tác, không có script) thì mở app OCR thay vì cửa sổ Python.
# Nằm trong Lib\site-packages nên Python tự nạp (module sitecustomize). Có đối số (-m, -c, tên script) thì không làm gì.
SITECUSTOMIZE = r'''"""Bam dup OCR-TiengViet.exe (khong co doi so) thi mo app OCR thay vi cua so Python."""
import sys

if sys.argv == [""]:
    import os
    import traceback

    app_dir = os.path.join(os.path.dirname(os.path.abspath(sys.executable)), "app")
    try:
        os.chdir(app_dir)
        sys.argv = [os.path.join(app_dir, "app.py")]
        import runpy

        runpy.run_path(sys.argv[0], run_name="__main__")
    except SystemExit:
        pass
    except BaseException:
        traceback.print_exc()
        try:
            input("\nApp bi loi. Nhan Enter de dong cua so nay...")
        except EOFError:
            pass
    os._exit(0)
'''
PTH_LINES = ["DLLs", "Lib", "Lib\\site-packages", "app", "import site"]   # app\ = thư mục có app.py


def make_portable(dest: Path) -> Path:
    r"""Ghép build\stage thành bản chạy được ngay (cũng là bố cục của file .zip):

        OCR-TiengViet.exe                            python.exe đổi tên (có chữ ký số): bấm đúp là mở app
        python311.dll, DLLs\, Lib\, python311._pth   Python và thư viện (Lib\site-packages)
        app\                                         mã nguồn app; app\tools\tesseract, app\models\tessdata_best

    Lối vào là file .exe có chữ ký chứ không phải .bat: file .zip tải từ web làm mọi file mang dấu
    "tải từ Internet", và Smart App Control chặn bấm đúp .bat/.lnk mang dấu đó nhưng cho chạy .exe có chữ ký.
    Thư mục cũ đang bị khoá (app thử còn chạy, Explorer đang mở...) thì dùng tên khác."""
    if dest.exists():
        try:
            shutil.rmtree(dest)
        except OSError:
            import time

            log(f"  [chu y] {dest} dang bi khoa - dung thu muc khac")
            dest = dest.with_name(f"{dest.name}_{time.strftime('%H%M%S')}")
    shutil.copytree(STAGE / "runtime", dest)
    (dest / "python.exe").rename(dest / LAUNCHER)
    (dest / "pythonw.exe").unlink(missing_ok=True)
    ver = f"{sys.version_info.major}{sys.version_info.minor}"
    (dest / f"python{ver}._pth").write_text("\n".join(PTH_LINES) + "\n", encoding="ascii")
    shutil.copytree(STAGE / "sp-core", dest / "Lib" / "site-packages", dirs_exist_ok=True)
    (dest / "Lib" / "site-packages" / "sitecustomize.py").write_text(SITECUSTOMIZE, encoding="utf-8")
    skip = set(UNINSTALL_FILES) | {"run_app.bat", "tai_model.bat"}   # .bat bị Smart App Control chặn khi tải từ web
    shutil.copytree(STAGE / "app", dest / "app", ignore=lambda _d, names: [n for n in names if n in skip])
    shutil.copytree(STAGE / "tesseract", dest / "app" / "tools" / "tesseract")
    shutil.copytree(STAGE / "tessdata", dest / "app" / "models" / "tessdata_best")
    log(f"Ban chay thu: {dest}  ({size_mb(dest):.0f} MB)")
    return dest


ZIP_ROOT = "OCR-TiengViet"
GUIDE = """OCR tiếng Việt – bản chạy không cần cài đặt
=============================================

1. Nếu tải file .zip này từ trình duyệt: bấm chuột phải vào file .zip -> Properties -> tick
   «Unblock» (nếu có) -> OK, RỒI MỚI giải nén. Sau đó giải nén toàn bộ ra một thư mục bất kỳ
   (không chạy trực tiếp trong cửa sổ .zip). Nên giải nén gần ổ đĩa (ví dụ D:\\OCR-TiengViet):
   Windows giới hạn đường dẫn 260 ký tự, thư mục quá sâu thì không giải nén được thư viện Vintern.
2. Bấm đúp OCR-TiengViet.exe để mở app (trình duyệt tự mở http://127.0.0.1:8686).
   Đóng cửa sổ đen = tắt app.
3. Dùng Tesseract (dữ liệu vie_agri – Văn bản Agribank) được ngay, không cần mạng.
   Muốn dùng Vintern: bấm nút «Tải Vintern» trong app (khoảng 4 GB, cần mạng).
4. Gỡ bỏ: xoá thư mục này. File Word đã xuất nằm trong app\\outputs.

Không cần quyền quản trị và không ghi gì vào hệ thống.

Nếu Windows báo "An Application Control policy has blocked this file" (Smart App Control):
file đang mang dấu «tải từ Internet». Xoá thư mục đã giải nén, Unblock file .zip như bước 1 rồi
giải nén lại. Hãy bấm đúp trực tiếp OCR-TiengViet.exe (không qua lối tắt hay file .bat).
"""


def make_zip() -> Path:
    """Nén bản chạy được ngay (make_portable) thành dist\\OCR-TiengViet.zip.

    Không có file .exe nào do mình tự dựng: OCR-TiengViet.exe là python.exe có chữ ký số của nhà phát hành
    Python, nên máy bật Smart App Control vẫn chạy được mà không cần ký số bộ cài."""
    import zipfile

    DIST.mkdir(exist_ok=True)
    out = DIST / "OCR-TiengViet.zip"
    out.unlink(missing_ok=True)
    src = make_portable(BUILD / "zipsrc")   # bản sạch, chưa từng chạy (không có __pycache__, uploads...)
    log(f"\nNen {out.name} (deflate muc 9)...")
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
        for f in sorted(p for p in src.rglob("*") if p.is_file()):
            if "__pycache__" in f.parts or f.suffix == ".pyc":
                continue
            zf.write(f, f"{ZIP_ROOT}/{f.relative_to(src).as_posix()}")
        zf.writestr(f"{ZIP_ROOT}/HUONG_DAN.txt", GUIDE.replace("\n", "\r\n").encode("utf-8-sig"))
    shutil.rmtree(src, ignore_errors=True)
    log(f"Da tao: {out}  ({out.stat().st_size / 1048576:.0f} MB)")
    return out


def find_iscc() -> Path:
    candidates = [
        os.environ.get("ISCC_EXE"),
        Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Inno Setup 6" / "ISCC.exe",
        Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "Inno Setup 6" / "ISCC.exe",
        shutil.which("ISCC"),
    ]
    for c in candidates:
        if c and Path(c).is_file():
            return Path(c)
    raise SystemExit("Chua cai Inno Setup 6:  winget install --id JRSoftware.InnoSetup -e")


def compile_setup() -> None:
    DIST.mkdir(exist_ok=True)
    log("\nBien dich bo cai (nen LZMA2, mat vai phut)...")
    subprocess.run([str(find_iscc()), "/Qp", f"/O{DIST}", str(ISS)], check=True)
    exe = DIST / "OCR-TiengViet-Setup.exe"
    log(f"\nDa tao: {exe}  ({exe.stat().st_size / 1048576:.0f} MB)")


def smoke_test() -> None:
    """Chạy thử bản chạy-ngay bằng chính Python/thư viện của nó (installer\\kiem_tra_ban_cai.py), rồi bấm đúp
    OCR-TiengViet.exe (không đối số) xem app có tự mở không."""
    import json
    import time
    import urllib.request

    log("\nChay thu ban dong goi (Python + thu vien cua chinh no, khong dung .venv)...")
    portable = make_portable(BUILD / "portable")
    exe = portable / LAUNCHER
    proc = subprocess.run([str(exe), str(Path(__file__).with_name("kiem_tra_ban_cai.py"))], cwd=str(portable))
    if proc.returncode != 0:
        raise SystemExit("Chay thu THAT BAI - khong tao file nen. Xem loi o tren.")

    # Bấm đúp OCR-TiengViet.exe = chạy không đối số: sitecustomize phải mở app
    port = "8697"
    env = dict(os.environ, OCR_PORT=port, OCR_NO_BROWSER="1")
    app = subprocess.Popen([str(exe)], cwd=str(portable), env=env, stdin=subprocess.DEVNULL,
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=0x08000000)
    ok = False
    try:
        for _ in range(40):
            time.sleep(1)
            if app.poll() is not None:
                break
            try:
                with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/status", timeout=2) as r:  # noqa: S310
                    ok = bool(json.load(r).get("engines"))
                for path, want in (("/static/kieu.js", b"kiemChuan"), ("/static/kieu.css", b"k-card"), ("/api/kieu-van-ban", b"bo_cuc")):
                    with urllib.request.urlopen(f"http://127.0.0.1:{port}{path}", timeout=5) as r:  # noqa: S310
                        ok = ok and want in r.read()
                break
            except OSError:
                continue
    finally:
        app.kill()
        app.wait()
    log(f"  [{'OK' if ok else 'LOI'}] bam dup {LAUNCHER} (khong doi so) -> app tu mo")
    if not ok:
        raise SystemExit("Bam dup OCR-TiengViet.exe khong mo duoc app - khong tao file nen.")


if __name__ == "__main__":
    args = sys.argv[1:]
    if subprocess.run([sys.executable, "-X", "utf8", str(Path(__file__).resolve().parent.parent / "kiem_tra_dong_bo.py")]).returncode:
        raise SystemExit("Ba ban (Python, .NET, add-in) dang lech nhau - khong dong goi.")
    if "--refresh-finetune" in args:
        log("0/5 Model fine-tune...")
        refresh_finetuned(ask=sys.stdin.isatty())
    stage()
    if "--test" in args:
        smoke_test()
    elif "--portable" in args:
        make_portable(BUILD / "portable")
    if "--stage" not in args:
        make_zip()
        if "--setup" in args:   # bộ cài .exe (chưa ký số nên Smart App Control chặn) – mặc định chỉ tạo .zip
            compile_setup()
