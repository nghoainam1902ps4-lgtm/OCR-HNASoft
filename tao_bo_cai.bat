@echo off
rem Bam dup de dung lai bo cai dist\OCR-TiengViet-Setup.exe tu ma nguon va du lieu hien tai:
rem   - xuat lai model fine-tune (vie_agri) neu checkpoint moi hon file .traineddata da xuat
rem   - gom app, Python, thu vien, Tesseract, du lieu tieng Viet
rem   - chay thu ban do bang chinh Python cua bo cai (loi thi dung, khong tao Setup)
rem   - bien dich bang Inno Setup 6
cd /d "%~dp0"
title Tao bo cai OCR tieng Viet
set "PY=.venv\Scripts\python.exe"
if not exist "%PY%" (
  echo [LOI] Khong thay %PY% - can tao .venv truoc ^(xem README.md, muc "Cai lai tu dau"^).
  goto :het
)
echo === Dung bo cai OCR tieng Viet ===
echo Mat khoang 5-10 phut. Khong dong cua so nay.
echo.
"%PY%" installer\build_installer.py --refresh-finetune --test
if errorlevel 1 (
  echo.
  echo [LOI] Dung bo cai that bai - xem thong bao loi o tren.
  goto :het
)
echo.
echo Xong. Mo thu muc dist...
explorer /select,"%~dp0dist\OCR-TiengViet-Setup.exe"
:het
echo.
pause
