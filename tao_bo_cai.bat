@echo off
rem Bam dup de dung lai file nen dist\OCR-TiengViet.zip tu ma nguon va du lieu hien tai:
rem   - xuat lai model fine-tune (vie_agri) neu checkpoint moi hon file .traineddata da xuat
rem   - gom app, Python, thu vien, Tesseract, du lieu tieng Viet
rem   - chay thu ban do bang chinh Python cua ban dong goi (loi thi dung, khong tao file nen)
rem   - nen thanh .zip (khong dung file .exe nao tu dung nen may bat Smart App Control van chay duoc)
rem Muon dung them bo cai .exe (Inno Setup 6, chua ky so): them tham so --setup o dong lenh ben duoi.
cd /d "%~dp0"
title Tao file nen OCR tieng Viet
set "PY=.venv\Scripts\python.exe"
if not exist "%PY%" (
  echo [LOI] Khong thay %PY% - can tao .venv truoc ^(xem README.md, muc "Cai lai tu dau"^).
  goto :het
)
echo === Dung ban chay OCR tieng Viet ===
echo Mat khoang 2-3 phut. Khong dong cua so nay.
echo.
"%PY%" installer\build_installer.py --refresh-finetune --test
if errorlevel 1 (
  echo.
  echo [LOI] Dung that bai - xem thong bao loi o tren.
  goto :het
)
echo.
echo Xong. Mo thu muc dist...
explorer /select,"%~dp0dist\OCR-TiengViet.zip"
:het
echo.
pause
