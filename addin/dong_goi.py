"""Đóng gói add-in Word «HNA Văn bản» (bản portable: giải nén là dùng) -> build/addin_stage/HNA-VanBan (có cả hai tệp bật add-in) và hai gói dist/HNA-VanBan-exe.zip, dist/HNA-VanBan-bat.zip (mỗi gói một tệp bật), kèm chạy thử bộ chính tả.

    .venv\\Scripts\\python.exe addin\\dong_goi.py [--khong-nen]

Gói:  HNA-VanBan.exe (bật / tắt add-in trong Word ngay tại thư mục giải nén, không cài đặt)
      hoặc Bat-Tat-HNA-VanBan.bat (gói -bat; cùng việc, cho máy chặn chạy tệp .exe: chỉ dùng reg.exe của Windows)
      Thu_vien\\ (HnaVB.Loader32/64.dll – Word nạp; HnaVB.*.dll – add-in .NET, AnyCPU)
      OCR\\ (nguyên app OCR-TiengViet .NET 64-bit, kèm HnaVB.ChinhTa.exe – tiến trình chính tả dùng chung thư viện, mô hình)
      templates\\  SpellCheck\\  docs\\  mau_tron\\
Chạy kiem_tra_dong_bo.py trước (ba bản lệch nhau thì dừng) và dựng lại app OCR từ mã nguồn hiện tại."""
import json, os, shutil, subprocess, sys, tempfile, time, zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
STAGE = ROOT / "build" / "addin_stage" / "HNA-VanBan"
# mỗi gói bỏ tệp bật của gói kia: máy chặn .exe dùng gói -bat (không có HNA-VanBan.exe)
ZIPS = {ROOT / "dist" / "HNA-VanBan-exe.zip": "Bat-Tat-HNA-VanBan.bat", ROOT / "dist" / "HNA-VanBan-bat.zip": "HNA-VanBan.exe"}
ZIP_CU = ROOT / "dist" / "HNA-VanBan.zip"
NET = ROOT / "build" / "dotnet_stage" / "OCR-TiengViet-NET"
SRC = HERE / "src"
sys.path.insert(0, str(ROOT / "installer"))
import build_dotnet  # noqa: E402


def build():
    r = subprocess.run(["dotnet", "build", str(SRC / "HnaVB.sln"), "-c", "Release", "-v", "q", "-nologo"], capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode:
        print(r.stdout[-4000:]); sys.exit("[LOI] build that bai")


def loader():
    """Bộ nạp C++ (src/HnaVB.Loader) cho Word 32-bit và 64-bit; CRT tĩnh nên không cần cài thư viện Visual C++."""
    vs = subprocess.run([r"C:\Program Files (x86)\Microsoft Visual Studio\Installer\vswhere.exe", "-latest", "-products", "*", "-requires",
                         "Microsoft.VisualStudio.Component.VC.Tools.x86.x64", "-property", "installationPath"], capture_output=True, text=True).stdout.strip()
    if not vs:
        sys.exit("[LOI] can Visual Studio co C++ de dung bo nap")
    src = SRC / "HnaVB.Loader"
    for bits, arch, fw in (("32", "amd64_x86", "Framework"), ("64", "amd64", "Framework64")):
        out = src / "obj" / bits
        out.mkdir(parents=True, exist_ok=True)
        bat = out / "dung.bat"
        bat.write_text(f"""@echo off
call "{vs}\\VC\\Auxiliary\\Build\\vcvarsall.bat" {arch} >nul || exit /b 1
rc /nologo /fo loader.res "{src}\\loader.rc" || exit /b 1
cl /nologo /LD /O2 /MT /W3 /EHsc /GS /utf-8 /DUNICODE /D_WIN32_WINNT=0x0601 /I "%WINDIR%\\Microsoft.NET\\{fw}\\v4.0.30319" "{src}\\loader.cpp" loader.res /Fe:HnaVB.Loader{bits}.dll /link /DEF:"{src}\\loader.def" /DYNAMICBASE /NXCOMPAT ole32.lib oleaut32.lib mscoree.lib || exit /b 1
""", encoding="mbcs")
        r = subprocess.run(["cmd", "/c", str(bat)], cwd=out, capture_output=True, text=True, errors="replace")
        if r.returncode:
            print(r.stdout[-3000:], r.stderr[-1000:]); sys.exit("[LOI] dung bo nap that bai")


MAU_TRON = ("mau_tron_danh_sach.xlsx", "mau_tron_dieu_chinh_lai_suat.docx")


def stage():
    if STAGE.exists():
        shutil.rmtree(STAGE)
    lib = STAGE / "Thu_vien"
    lib.mkdir(parents=True)
    shutil.copy2(SRC / "HnaVB.KhoiDong" / "bin" / "Release" / "net48" / "HNA-VanBan.exe", STAGE / "HNA-VanBan.exe")
    # tệp .bat phải giữ CRLF và UTF-8 không BOM (chcp 65001), dù kho git lấy về theo kiểu nào
    bat = (HERE / "Bat-Tat-HNA-VanBan.bat").read_bytes().replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")
    assert not bat.startswith(b"\xef\xbb\xbf"), "Bat-Tat-HNA-VanBan.bat khong duoc co BOM"
    (STAGE / "Bat-Tat-HNA-VanBan.bat").write_bytes(bat)
    out = SRC / "HnaVB.Addin" / "bin" / "Release" / "net48"
    for n in ["HnaVB.Addin.dll", "HnaVB.Core.dll", "HnaVB.UI.dll", "HnaVB.WordEngine.dll"]:
        shutil.copy2(out / n, lib / n)
    for bits in ("32", "64"):
        shutil.copy2(SRC / "HnaVB.Loader" / "obj" / bits / f"HnaVB.Loader{bits}.dll", lib / f"HnaVB.Loader{bits}.dll")
    shutil.copytree(NET, STAGE / "OCR", ignore=shutil.ignore_patterns("licenses", "HUONG-DAN.txt"))
    wout = SRC / "HnaVB.ChinhTa" / "bin" / "Release" / "net472"
    for n in ("HnaVB.ChinhTa.exe", "HnaVB.ChinhTa.exe.config"):
        shutil.copy2(wout / n, STAGE / "OCR" / n)
    shutil.copytree(HERE / "templates", STAGE / "templates")
    shutil.copytree(HERE / "SpellCheck", STAGE / "SpellCheck")
    shutil.copytree(HERE / "docs", STAGE / "docs")
    (STAGE / "mau_tron").mkdir()                 # chỉ hai tệp dữ liệu giả; tệp khác để ở đó (kết quả trộn thử, mẫu, danh sách thật) không bao giờ vào gói
    for n in MAU_TRON:
        shutil.copy2(HERE / "mau_tron" / n, STAGE / "mau_tron" / n)
    la = [f.name for f in (HERE / "mau_tron").iterdir() if f.name not in MAU_TRON]
    if la:
        print(f"  [..] mau_tron: bo qua {len(la)} tep, thu muc khong thuoc goi")
    shutil.copytree(NET / "licenses", STAGE / "licenses")
    roi = [f.name for f in STAGE.iterdir() if f.is_file() and f.name not in ("HNA-VanBan.exe", "Bat-Tat-HNA-VanBan.bat")]
    assert not roi, f"tep roi o thu muc goc: {roi}"


def smoke():
    """Nói chuyện với HnaVB.ChinhTa.exe như add-in: nạp, quét hai chế độ, hủy, nạp lại từ điển, thoát."""
    with tempfile.TemporaryDirectory() as d:
        p = subprocess.Popen([str(STAGE / "OCR" / "HnaVB.ChinhTa.exe"), str(Path(d) / "từ điển")], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE)

        def send(**m):
            p.stdin.write((json.dumps(m, ensure_ascii=False) + "\n").encode("utf-8")); p.stdin.flush()

        def until(*types):
            while True:
                line = p.stdout.readline()
                if not line:
                    sys.exit("[LOI] bo chinh ta thoat som: " + p.stderr.read().decode("utf-8", "replace"))
                m = json.loads(line.decode("utf-8"))
                if m["type"] in types:
                    return m
        m = until("ready", "error")
        assert m["type"] == "ready", m
        text = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\rCông ty đã tổ chứt hội ngị tổng kết năm 2026.\rNội dung này viết đúng chính tả.\r"
        res = {}
        for mode in ("hybrid", "ultra"):
            send(cmd="scan", requestId=mode, snapshotId="s", mode=mode, text=text)
            m = until("result", "error")
            assert m["type"] == "result", m
            for x in m["mistakes"]:
                assert text[x["start"]:x["end"]] == x["wrong"], x
            res[mode] = [(x["wrong"], x["right"]) for x in m["mistakes"]]
        assert ("ngị", "nghị") in res["hybrid"] and ("chứt", "chức") in res["ultra"], res
        assert len(res["ultra"]) >= len(res["hybrid"])
        send(cmd="cancel", requestId="x"); until("cancelled")
        send(cmd="reload_dictionaries", revision=2); until("dictionaries_loaded")
        send(cmd="shutdown"); until("goodbye"); p.wait(10)
        print("  [OK] bo chinh ta:", json.dumps(res, ensure_ascii=True))


def smoke_ocr():
    """App OCR trong gói add-in: OCR một ảnh ra Word căn chỉnh bằng dòng lệnh; mở ở chế độ --word, nhận lệnh «hien», còn sống."""
    exe = STAGE / "OCR" / "OCR-TiengViet.exe"
    with tempfile.TemporaryDirectory() as d:
        out = Path(d) / "a.docx"
        r = subprocess.run([str(exe), "--ocr", str(ROOT / "samples" / "mau_quyet_dinh.png"), "--nd30", str(out)], capture_output=True)
        assert r.returncode == 0 and out.stat().st_size > 3000, r.stderr[-500:]
        p = subprocess.Popen([str(exe), "--word"], stdin=subprocess.PIPE, stdout=subprocess.PIPE, env=dict(os.environ, TU_DIEN_DIR=str(Path(d) / "tu dien")))
        try:
            time.sleep(4)
            p.stdin.write(b'{"lenh": "hien"}\n'); p.stdin.flush()
            time.sleep(0.5)
            assert p.poll() is None and (Path(d) / "tu dien" / "tudien.txt").is_file()
        finally:
            p.kill(); p.wait()
    print("  [OK] app OCR kem theo: dong lenh va che do mo tu Word")


if __name__ == "__main__":
    if subprocess.run([sys.executable, "-X", "utf8", str(ROOT / "kiem_tra_dong_bo.py")]).returncode:
        sys.exit("[LOI] ba ban dang lech nhau - khong dong goi")
    build(); loader(); build_dotnet.build(); build_dotnet.stage(); stage(); smoke(); smoke_ocr()
    size = sum(f.stat().st_size for f in STAGE.rglob("*") if f.is_file())
    print(f"  [OK] goi: {STAGE} ({size / 1e6:.0f} MB)")
    if "--khong-nen" not in sys.argv:
        ZIP_CU.unlink(missing_ok=True)  # tên gói cũ (đến 1.1.1 có cả hai tệp bật)
        for zp, bo in ZIPS.items():
            zp.parent.mkdir(exist_ok=True)
            with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
                for f in sorted(STAGE.rglob("*")):
                    if f.is_file() and f != STAGE / bo:
                        z.write(f, f.relative_to(STAGE.parent))
            print(f"  [OK] {zp} ({zp.stat().st_size / 1e6:.0f} MB, khong co {bo})")
