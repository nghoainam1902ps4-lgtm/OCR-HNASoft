@echo off
cd /d "%~dp0"
title Tai model OCR
set "PY=runtime\python.exe"
if not exist "%PY%" set "PY=.venv\Scripts\python.exe"
if not exist "%PY%" (
  echo [LOI] Khong tim thay Python ^(runtime\ hoac .venv\^).
  pause
  exit /b 1
)
echo Tai model cho app OCR tieng Viet ^(tai do co the chay lai, phan da tai duoc giu nguyen^)
echo.
echo   1. Vintern-1B-v3_5        ^(khoang 3,5 GB^)
echo   2. Tesseract tieng Viet   ^(12 MB^)
echo   3. Ca hai
echo.
set "CHON=3"
set /p "CHON=Chon 1, 2 hoac 3 [3]: "
set "TEN=vintern tesseract"
if "%CHON%"=="1" set "TEN=vintern"
if "%CHON%"=="2" set "TEN=tesseract"
"%PY%" download_model.py %TEN%
echo.
pause
