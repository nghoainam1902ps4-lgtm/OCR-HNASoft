"""Chạy thử bản cài (build\\portable) bằng ĐÚNG Python và thư viện của bộ cài, trước khi biên dịch Setup.

    build\\portable\\OCR-TiengViet.exe installer\\kiem_tra_ban_cai.py

build_installer.py --test gọi file này. Đi qua đường xử lý thật của app (_run_job) với Tesseract cho:
ảnh PNG, PDF chữ vector, PDF scan 300 dpi (có bước làm sạch trang scan), rồi xuất Word.
Thiếu gói nào (vd numpy chỉ có khi tải Vintern) thì báo lỗi và trả mã 1. Cuối cùng kiểm tra certifi nạp được từ
thư viện của bản cài (nút «Tải Vintern» cần, mà đường xử lý Tesseract không đụng tới nên thiếu cũng không lộ ra).
"""
import os
import shutil
import sys
import time
import traceback
from pathlib import Path

os.environ["OCR_NO_BROWSER"] = "1"
sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def main() -> int:
    import pymupdf
    from PIL import Image

    import app
    import tesseract_engine

    base = Path(app.__file__).parent
    samples = base / "samples"
    work = app.UPLOAD_DIR / "kiem_tra_ban_cai"
    shutil.rmtree(work, ignore_errors=True)
    work.mkdir(parents=True)

    # PDF scan: nhúng ảnh mẫu với độ phân giải 300 dpi (app sẽ làm sạch trang scan >= 200 dpi)
    img = samples / "mau_quyet_dinh.png"
    w, h = Image.open(img).size
    scan_pdf = work / "scan_300dpi.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=w * 72 / 300, height=h * 72 / 300)
    page.insert_image(page.rect, filename=str(img))
    doc.save(str(scan_pdf))
    doc.close()

    lang = tesseract_engine.default_lang()
    print(f"Tesseract: {tesseract_engine.find_tesseract()}  | du lieu: {tesseract_engine.list_langs()} | mac dinh: {lang}")
    cases = [("anh PNG", img), ("PDF chu vector", samples / "mau_2_trang.pdf"), ("PDF scan 300 dpi", scan_pdf)]
    failed = 0
    for i, (label, src) in enumerate(cases):
        job = app.Job(id=f"kiemtra{i}", name=src.name, opts={
            "engine": "tesseract", "psm": 3, "join_lines": True, "tess_lang": lang,
            "prompt": "", "max_num": 6, "num_beams": 1, "max_new_tokens": 2048,
            "repetition_penalty": 1.1, "page_break": True, "careful": "auto",
        })
        job.dir.mkdir(parents=True, exist_ok=True)
        dest = job.dir / f"src_0{src.suffix.lower()}"
        shutil.copy2(src, dest)
        job.pages.append(app.Page(label=label, source=dest, page_index=0))
        t = time.time()
        app._run_job(job)
        p = job.pages[0]
        ok = job.status == "done" and len(p.text.strip()) > 50 and job.docx_path and job.docx_path.is_file()
        nd30 = None
        if ok:   # file Word căn chỉnh theo Nghị định 30 (nút thứ hai trong app)
            try:
                nd30 = app.build_docx_nd30([app.PageInput(p.text, p.layout)],
                                           job.docx_path.with_name(job.docx_path.stem + "_ND30.docx"))
            except Exception as exc:  # noqa: BLE001
                ok, job.error = False, f"Word NĐ 30 loi: {exc}"
        if ok:
            try:
                xlsx = job.docx_path.with_suffix(".xlsx")
                app.build_xlsx(nd30, xlsx)
                xlsx.unlink()
            except Exception as exc:  # noqa: BLE001
                ok, job.error = False, f"Excel loi: {exc}"
        if label.startswith("PDF scan") and p.scan_dpi < 200:
            ok = False
            job.error = (job.error or "") + f" (khong nhan ra trang scan: scan_dpi={p.scan_dpi})"
        print(f"  [{'OK' if ok else 'LOI'}] {label}: {time.time() - t:.1f}s, {len(p.text)} ky tu"
              + (f", scan {p.scan_dpi} dpi" if p.scan_dpi else "") + f", model {p.model}"
            + (", doc ky" if p.careful else "") + (", Word ND30 co" if nd30 else "") + (f" - {job.error}" if not ok else ""))
        failed += not ok
        if job.docx_path:
            job.docx_path.unlink(missing_ok=True)
        if nd30:
            nd30.unlink(missing_ok=True)
    shutil.rmtree(app.UPLOAD_DIR, ignore_errors=True)
    print(f"  Vintern: {'co thu vien' if app.VINTERN_LIBS else 'chua tai (dung - ban cai khong kem)'}"
          f", nut tai: {'co' if app._vintern_downloadable() else 'KHONG'}")
    if not app.VINTERN_LIBS and not app._vintern_downloadable():
        print("  [LOI] khong co vintern_wheels.json - nguoi dung se khong tai duoc Vintern")
        failed += 1
    failed += not check_certifi()
    return 1 if failed else 0


def check_certifi() -> bool:
    """certifi phải nằm trong thư viện của bản cài: «Tải Vintern» (huggingface_hub -> requests -> import certifi) và
    tải qua HTTPS trên máy ít chứng chỉ gốc cần nó, mà danh sách wheel của Vintern không kèm (coi như đã có sẵn)."""
    try:
        import certifi

        pem = Path(certifi.where())
        ok = pem.is_file() and pem.stat().st_size > 10_000
        note = f"{pem} ({pem.stat().st_size // 1024} KB)" if ok else f"khong thay bo chung chi {pem}"
    except ImportError as exc:
        ok, note = False, f"khong nap duoc ({exc}) - «Tai Vintern» se loi sau khi tai xong thu vien"
    print(f"  [{'OK' if ok else 'LOI'}] certifi: {note}")
    return ok


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception:  # noqa: BLE001
        traceback.print_exc()
        sys.exit(1)
