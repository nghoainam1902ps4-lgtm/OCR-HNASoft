"""Dựng bản .NET Framework 4.7.2 của app OCR (Tesseract + sửa chính tả ProtonX, không cần Python): dist\\OCR-TiengViet-NET.zip.

    .venv\\Scripts\\python.exe installer\\build_dotnet.py          biên dịch, gom file, chạy thử, nén
    .venv\\Scripts\\python.exe installer\\build_dotnet.py --no-test

Cần: .NET SDK (lệnh dotnet) và bộ tham chiếu .NET Framework 4.7.2 (có sẵn khi cài Visual Studio / Build Tools),
Visual Studio 2022 hoặc Build Tools (lấy thư viện Visual C++ được phép phân phối kèm, thư mục VC\\Redist; hoặc đặt
biến VCREDIST_DIR trỏ tới thư mục Microsoft.VC14x.CRT x64), Tesseract cài trên máy (để lấy tesseract.exe và DLL),
mô hình models\\protonx (dựng bằng installer\\protonx_onnx.py). Bản dựng ra chạy trên Windows 10 (từ bản 1803) / 11
64-bit, vốn có sẵn .NET Framework 4.7.2 trở lên; không cần cài thêm gì.

Nội dung gói (thư mục OCR-TiengViet-NET):
    OCR-TiengViet.exe, OcrCore.dll       app và thư viện OCR (C#, .NET Framework 4.7.2)
    pdfium.dll                           đọc PDF (PDFium, giấy phép BSD/Apache – PDFIUM_LICENSE.txt)
    onnxruntime.dll, Microsoft.ML.OnnxRuntime.dll, System.*.dll
                                         chạy mô hình sửa chính tả (ONNX Runtime, MIT – licenses\\)
    msvcp140*.dll, vcruntime140*.dll     thư viện Visual C++ 2022 (ONNX Runtime cần; Windows cũ chỉ có bản 2015/2017)
    tools\\tesseract\\                    tesseract.exe và DLL
    models\\tessdata_best\\               vie, vie_agri, vie_agri150
    models\\protonx\\                     mô hình sửa câu ProtonX (ONNX int8, giấy phép phi thương mại – LICENSE.md)
    static\\, dictionaries\\               giao diện web (dùng chung với bản Python), từ điển nghiệp vụ
    tu_dien\\                            từ điển tiếng Việt của VBTM: tudien.txt (chính), tudung.txt / tusai.txt (người dùng sửa được)
"""
from __future__ import annotations

import json
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import time
import urllib.request
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DOTNET = ROOT / "dotnet"
STAGE = ROOT / "build" / "dotnet_stage" / "OCR-TiengViet-NET"
DIST = ROOT / "dist" / "OCR-TiengViet-NET.zip"
OUT = DOTNET / "OcrApp" / "bin" / "Release" / "net472"
PROTONX = ROOT / "models" / "protonx"
PROTONX_FILES = ["encoder_model.onnx", "decoder_model_merged.onnx", "tokenizer.json", "phrase_rules.json", "LICENSE.md"]
MANAGED = ["OCR-TiengViet.exe", "OCR-TiengViet.exe.config", "OcrCore.dll", "Microsoft.ML.OnnxRuntime.dll", "onnxruntime.dll",
           "System.Buffers.dll", "System.Memory.dll", "System.Numerics.Vectors.dll", "System.Runtime.CompilerServices.Unsafe.dll"]
VCRT = ["msvcp140.dll", "msvcp140_1.dll", "vcruntime140.dll", "vcruntime140_1.dll"]
ORT_VERSION = "1.32.0"
TESSDATA = ["vie", "vie_agri", "vie_agri150"]

sys.path.insert(0, str(Path(__file__).parent))
import build_installer as bi  # noqa: E402


def log(*a):
    print(*a, flush=True)


def build() -> None:
    log("1/4 Bien dich (dotnet build, .NET Framework 4.7.2)...")
    p = subprocess.run(["dotnet", "build", str(DOTNET / "OcrApp" / "OcrApp.csproj"), "-c", "Release", "-nologo"],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    if p.returncode != 0:
        raise SystemExit("Bien dich loi:\n" + p.stdout[-3000:] + p.stderr[-2000:])


def find_vcredist() -> Path:
    """Thư mục Microsoft.VC14x.CRT (x64) mới nhất của Visual Studio / Build Tools, hoặc biến VCREDIST_DIR."""
    env = os.environ.get("VCREDIST_DIR")
    cands = [Path(env)] if env else []
    for base in (os.environ.get("ProgramFiles", r"C:\Program Files"), os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")):
        cands += sorted(Path(base).glob("Microsoft Visual Studio/*/*/VC/Redist/MSVC/*/x64/Microsoft.VC14*.CRT"),
                        key=lambda p: [int(x) if x.isdigit() else 0 for x in p.parent.parent.name.split(".")], reverse=True)
    for c in cands:
        if all((c / f).is_file() for f in VCRT):
            return c
    raise SystemExit("Khong tim thay thu vien Visual C++ 2022 (VC\\Redist\\MSVC\\...\\x64\\Microsoft.VC143.CRT). "
                     "Cai Visual Studio 2022 / Build Tools hoac dat bien VCREDIST_DIR.")


def stage() -> None:
    log("2/4 Gom file...")
    if STAGE.exists():
        shutil.rmtree(STAGE)
    STAGE.mkdir(parents=True)
    for name in MANAGED:
        shutil.copy2(OUT / name, STAGE / name)
    crt = find_vcredist()
    for name in VCRT:
        shutil.copy2(crt / name, STAGE / name)
    log(f"  Visual C++: {crt}")
    lic = STAGE / "licenses"
    lic.mkdir()
    nuget = Path(os.environ.get("NUGET_PACKAGES", Path.home() / ".nuget" / "packages"))
    shutil.copy2(nuget / "microsoft.ml.onnxruntime" / ORT_VERSION / "LICENSE", lic / "onnxruntime_LICENSE.txt")
    shutil.copy2(nuget / "microsoft.ml.onnxruntime" / ORT_VERSION / "ThirdPartyNotices.txt", lic / "onnxruntime_ThirdPartyNotices.txt")
    shutil.copy2(DOTNET / "native" / "pdfium.dll", STAGE / "pdfium.dll")
    shutil.copy2(DOTNET / "native" / "PDFIUM_LICENSE.txt", STAGE / "PDFIUM_LICENSE.txt")
    shutil.copy2(DOTNET / "HUONG-DAN.txt", STAGE / "HUONG-DAN.txt")
    (STAGE / "static").mkdir()
    for name in ("index.html", "app.ico"):
        shutil.copy2(ROOT / "static" / name, STAGE / "static" / name)
    shutil.copytree(ROOT / "dictionaries", STAGE / "dictionaries")
    shutil.copytree(DOTNET / "tu_dien", STAGE / "tu_dien")
    td = STAGE / "models" / "tessdata_best"
    td.mkdir(parents=True)
    for lang in TESSDATA:
        shutil.copy2(ROOT / "models" / "tessdata_best" / f"{lang}.traineddata", td / f"{lang}.traineddata")
    missing = [f for f in PROTONX_FILES if not (PROTONX / f).is_file()]
    if missing:
        raise SystemExit(f"Thieu mo hinh sua chinh ta {PROTONX}: {missing}. Dung bang installer\\protonx_onnx.py.")
    (STAGE / "models" / "protonx").mkdir(parents=True)
    for f in PROTONX_FILES:
        shutil.copy2(PROTONX / f, STAGE / "models" / "protonx" / f)
    bi.stage_tesseract(STAGE / "tools" / "tesseract")
    total = sum(f.stat().st_size for f in STAGE.rglob("*") if f.is_file())
    log(f"  {STAGE} ({total / 1048576:.0f} MB)")


def _free_port() -> int:
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def _post_json(url: str, obj) -> dict:
    req = urllib.request.Request(url, data=json.dumps(obj).encode("utf-8"), method="POST",
                                 headers={"Content-Type": "application/json"})
    return json.load(urllib.request.urlopen(req, timeout=30))


def smoke_test() -> None:
    log("3/4 Chay thu ban dong goi...")
    exe = STAGE / "OCR-TiengViet.exe"
    tmp = Path(tempfile.mkdtemp(prefix="ocrnet_"))
    failed = 0
    for sample, extra in (("mau_2_trang.pdf", []), ("mau_quyet_dinh.png", ["--chinh-ta"])):
        out = tmp / (Path(sample).stem + ".json")
        p = subprocess.run([str(exe), "--ocr", str(ROOT / "samples" / sample), "--json", str(out),
                            "--word", str(tmp / "a.docx"), "--nd30", str(tmp / "b.docx")] + extra,
                           capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=str(tmp))
        ok = p.returncode == 0 and out.is_file() and (tmp / "a.docx").is_file() and (tmp / "b.docx").is_file()
        pages = json.loads(out.read_text(encoding="utf-8")) if out.is_file() else []
        chars = sum(len(pg["text"]) for pg in pages)
        ok = ok and chars > 50
        if extra:
            ok = ok and all(not pg.get("spell_error") for pg in pages)
        log(f"  [{'OK' if ok else 'LOI'}] dong lenh {sample}{' + chinh ta' if extra else ''}: {len(pages)} trang, {chars} ky tu"
            + ("" if ok else " - " + (p.stderr or p.stdout)[-400:]))
        failed += not ok
    # Từ điển: "tổ chưc => tổ chức" trong tusai.txt phải được tự sửa (chạy trên bản sao, không đụng tu_dien của gói).
    dict_dir = tmp / "tu_dien"
    shutil.copytree(STAGE / "tu_dien", dict_dir)
    with open(dict_dir / "tusai.txt", "a", encoding="utf-8") as f:
        f.write("\ntổ chưc => tổ chức\n")
    (tmp / "in.txt").write_text("Công ty đã tổ chưc hội nghị.\n", encoding="utf-8")
    p = subprocess.run([str(exe), "--chinh-ta-tep", str(tmp / "out"), str(tmp / "in.txt")], capture_output=True,
                       text=True, encoding="utf-8", errors="replace", env=dict(os.environ, TU_DIEN_DIR=str(dict_dir)))
    res = json.loads((tmp / "out" / "in.json").read_text(encoding="utf-8")) if (tmp / "out" / "in.json").is_file() else {}
    ok = "tổ chức" in res.get("text", "")
    log(f"  [{'OK' if ok else 'LOI'}] tu dien tu sai: {ascii(res.get('text', '').strip())}" + ("" if ok else " - " + p.stderr[-300:]))
    failed += not ok
    port = _free_port()
    env = dict(os.environ, OCR_PORT=str(port), OCR_NO_BROWSER="1", TU_DIEN_DIR=str(dict_dir))
    proc = subprocess.Popen([str(exe)], env=env, cwd=str(STAGE), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        base = f"http://127.0.0.1:{port}"
        for _ in range(60):
            try:
                status = json.load(urllib.request.urlopen(base + "/api/status", timeout=2))
                break
            except OSError:
                time.sleep(0.5)
        else:
            raise RuntimeError("app khong mo cong")
        tess = [e for e in status["engines"] if e["id"] == "tesseract"][0]
        spell_ok = status["spell"]["available"]
        body, boundary = _multipart(ROOT / "samples" / "mau_quyet_dinh.png")
        req = urllib.request.Request(base + "/api/jobs", data=body, method="POST",
                                     headers={"Content-Type": f"multipart/form-data; boundary={boundary}"})
        job = json.load(urllib.request.urlopen(req, timeout=30))
        for _ in range(240):
            job = json.load(urllib.request.urlopen(f"{base}/api/jobs/{job['id']}", timeout=10))
            if job["status"] in ("done", "error", "cancelled"):
                break
            time.sleep(0.5)
        docs = [len(urllib.request.urlopen(f"{base}/api/jobs/{job['id']}/docx{q}", timeout=60).read()) for q in ("", "?kieu=nd30")]
        page = job.get("pages", [{}])[0]
        ok = tess["available"] and spell_ok and job["status"] == "done" and all(n > 2000 for n in docs) and not page.get("spell_error")
        log(f"  [{'OK' if ok else 'LOI'}] giao dien web: Tesseract {'san sang' if tess['available'] else 'KHONG'}, "
            f"chinh ta {'san sang' if spell_ok else 'KHONG'}, tac vu {job['status']} ({page.get('spell_seconds')} giay sua chinh ta), "
            f"Word {docs[0]} byte, Word ND30 {docs[1]} byte")
        failed += not ok
        added = _post_json(base + "/api/tu-dien", {"loai": "dung", "tu": "Từ Thử Nghiệm"})
        removed = _post_json(base + "/api/tu-dien", {"loai": "dung", "tu": "từ thử nghiệm", "xoa": True})
        ok = status.get("dictionary", {}).get("main_count", 0) > 50000 and added["changed"] and removed["changed"] \
            and "Từ Thử Nghiệm" in added["dung"] and "Từ Thử Nghiệm" not in removed["dung"]
        log(f"  [{'OK' if ok else 'LOI'}] quan ly tu dien: tu dien chinh {status.get('dictionary', {}).get('main_count')} tu, "
            f"them/xoa tu dung {'duoc' if ok else 'LOI'}")
        failed += not ok
    except Exception as exc:  # noqa: BLE001
        log(f"  [LOI] giao dien web: {exc}")
        failed += 1
    finally:
        proc.kill()
        shutil.rmtree(tmp, ignore_errors=True)
        shutil.rmtree(STAGE / "uploads", ignore_errors=True)
        shutil.rmtree(STAGE / "outputs", ignore_errors=True)
    if failed:
        raise SystemExit("Chay thu THAT BAI - khong tao file nen.")


def _multipart(path: Path):
    boundary = "----ocrnet" + str(int(time.time()))
    parts = []
    for name, value in (("engine", "tesseract"), ("careful", "auto"), ("spell", "true")):
        parts.append(f'--{boundary}\r\nContent-Disposition: form-data; name="{name}"\r\n\r\n{value}\r\n'.encode())
    parts.append(f'--{boundary}\r\nContent-Disposition: form-data; name="files"; filename="{path.name}"\r\n'
                 f"Content-Type: application/octet-stream\r\n\r\n".encode() + path.read_bytes() + b"\r\n")
    parts.append(f"--{boundary}--\r\n".encode())
    return b"".join(parts), boundary


def make_zip() -> None:
    log("4/4 Nen...")
    DIST.parent.mkdir(exist_ok=True)
    tmp = DIST.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for f in sorted(STAGE.rglob("*")):
            if f.is_file():
                z.write(f, Path(STAGE.name) / f.relative_to(STAGE))
    os.replace(tmp, DIST)
    log(f"Da tao: {DIST}  ({DIST.stat().st_size / 1048576:.0f} MB)")


def main() -> None:
    build()
    stage()
    if "--no-test" not in sys.argv:
        smoke_test()
    make_zip()


if __name__ == "__main__":
    main()
