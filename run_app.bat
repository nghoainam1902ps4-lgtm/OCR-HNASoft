@echo off
chcp 65001 >nul
cd /d "%~dp0"
title OCR tieng Viet
set "PY=runtime\python.exe"
if not exist "%PY%" set "PY=.venv\Scripts\python.exe"
if not exist "%PY%" (
  echo [LOI] Khong tim thay Python ^(runtime\ hoac .venv\^) - xem README.md de cai dat.
  pause
  exit /b 1
)
if not exist "models\Vintern-1B-v3_5\model.safetensors" if not exist "models\tessdata_best\vie.traineddata" (
  echo Chua co model nao, dang tai ve...
  "%PY%" download_model.py
)
echo Dang khoi dong app... Trinh duyet se tu mo http://127.0.0.1:8686
echo De tat app: dong cua so nay hoac nhan Ctrl+C.
"%PY%" app.py
pause
