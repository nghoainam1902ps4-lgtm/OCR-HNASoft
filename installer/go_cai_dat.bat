@echo off
cd /d "%~dp0"
title Go cai dat OCR tieng Viet
if not exist unins000.exe (
  echo Thu muc nay khong phai ban cai tu file Setup - khong co gi de go.
  pause
  exit /b 1
)
echo Thao tac nay go app OCR tieng Viet va xoa cac model da tai.
echo File Word trong thu muc outputs duoc giu lai.
echo.
set "OK=K"
set /p "OK=Go C roi nhan Enter de dong y go cai dat [K]: "
if /i not "%OK%"=="C" exit /b 0

rem Thu trinh go mac dinh cua bo cai truoc. Neu no chay duoc thi no xoa luon ca file .bat nay.
(
  unins000.exe /VERYSILENT /SUPPRESSMSGBOXES 2>nul
  if not exist app.py exit
)

rem Trinh go mac dinh khong chay (may bat Smart App Control chan file .exe khong co chu ky so):
rem xoa truc tiep muc trong danh sach ung dung, loi tat va cac thu muc cua app.
echo Trinh go mac dinh khong chay duoc tren may nay - dang go bang cach xoa truc tiep...
if exist runtime\python.exe runtime\python.exe go_cai_dat.py
for %%D in (models runtime tools static samples uploads __pycache__ vintern_libs vintern_libs.tmp) do if exist "%%D" rmdir /s /q "%%D"
del /q *.py *.md *.txt *.json unins000.* run_app.bat tai_model.bat 2>nul
rmdir outputs 2>nul
echo.
if exist outputs (echo Da go xong. Thu muc outputs con giu cac file Word da xuat.) else (echo Da go xong.)
pause
cd /d "%TEMP%"
(goto) 2>nul & del "%~f0" & rmdir "%~dp0" 2>nul
