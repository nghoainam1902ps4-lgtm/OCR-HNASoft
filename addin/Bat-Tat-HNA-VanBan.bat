@echo off
rem HNA Van ban - bat / tat add-in trong Word ma khong can chay tep .exe nao cua goi.
rem Lam dung viec cua HNA-VanBan.exe: chi ghi, xoa cac khoa cua chinh add-in trong HKCU, khong can quyen quan tri.
rem Dong lenh: /bat (bat), /tat (go khoi Word) - lam ngay, ma thoat 0 xong, 1 loi.
setlocal EnableExtensions DisableDelayedExpansion
chcp 65001 >nul
set "DIR=%~dp0"
if "%DIR:~-1%"=="\" set "DIR=%DIR:~0,-1%"
set "LIB=%DIR%\Thu_vien"
set "CLS_ADDIN={2767BC02-F68C-4A6B-AD04-AB4E36B94231}"
set "CLS_PANE={1B9A6C97-EFCB-4AED-8324-BD4D650831FE}"
set "PROGID=HnaVB.AddIn"
set "PANE=HnaVB.Addin.TaskPaneControl"
set "LOP=HKCU\Software\Classes"
set "LOP32=HKCU\Software\Classes\Wow6432Node"
set "KADDIN=HKCU\Software\Microsoft\Office\Word\Addins\%PROGID%"
set "OS64="
if /i "%PROCESSOR_ARCHITECTURE%"=="AMD64" set "OS64=1"
if /i "%PROCESSOR_ARCHITECTURE%"=="ARM64" set "OS64=1"
if defined PROCESSOR_ARCHITEW6432 set "OS64=1"
set "VIEW="
if defined OS64 set "VIEW=/reg:64"

if /i "%~1"=="/bat" goto :dong_bat
if /i "%~1"=="/tat" goto :dong_tat
title HNA Văn bản

:menu
cls
echo.
echo   HNA VĂN BẢN - add-in cho Word 2010 trở lên
echo   HNA Soft - Nguyễn Hoài Nam
echo   ------------------------------------------------------------
call :trang_thai
echo.
echo   1. Bật trong Word (dùng bản trong thư mục này)
echo   2. Gỡ khỏi Word (không xoá tệp nào)
echo   3. Mở hướng dẫn
echo   0. Thoát
echo.
choice /c 1230 /n /m "  Bấm số để chọn: "
if errorlevel 4 goto :eof
if errorlevel 3 goto :huong_dan
if errorlevel 2 goto :menu_tat
goto :menu_bat

:menu_bat
echo.
call :bat
if errorlevel 1 goto :menu_loi
echo   Đã bật. Thẻ «HNA Văn bản» sẽ có trên thanh công cụ của Word.
call :word_dang_mo
if not errorlevel 1 (
  echo   Word đang mở: hãy lưu tài liệu, đóng hết cửa sổ Word rồi mở lại.
  goto :menu_dung
)
choice /c CK /n /m "  Mở Word ngay? Bấm C (có) hoặc K (không): "
if errorlevel 2 goto :menu_dung
start "" winword.exe
if errorlevel 1 echo   Không tự mở được Word: hãy mở Word như thường ngày.
goto :eof

:menu_tat
echo.
call :tat
echo   Đã gỡ khỏi Word. Thư mục add-in, cấu hình và từ điển vẫn giữ nguyên.
call :word_dang_mo
if not errorlevel 1 echo   Word đang mở: hãy đóng hết cửa sổ Word rồi mở lại.
goto :menu_dung

:menu_loi
echo.
echo   Chưa bật được: %LOI%
goto :menu_dung

:huong_dan
start "" "%DIR%\docs\HuongDan_HNA_VanBan.html"
goto :menu

:menu_dung
echo.
echo   Bấm phím bất kỳ để quay lại.
pause >nul
goto :menu

:dong_bat
call :bat
if errorlevel 1 (
  echo %LOI% 1>&2
  exit /b 1
)
exit /b 0

:dong_tat
call :tat
exit /b 0

rem ------------------------------------------------------------ trạng thái

:trang_thai
call :doc "%LOP%\CLSID\%CLS_ADDIN%\InprocServer32"
set "DANG=%VAL%"
set "NAP="
reg query "%KADDIN%" /v LoadBehavior %VIEW% 2>nul | find "0x3" >nul && set "NAP=1"
if defined OS64 (set "BN=HnaVB.Loader64.dll") else (set "BN=HnaVB.Loader32.dll")
if not defined DANG goto :tt_chua
if not defined NAP goto :tt_word_tat
if /i "%DANG%"=="%LIB%\%BN%" (
  echo   Trạng thái: ĐANG BẬT trong Word từ thư mục này.
  goto :eof
)
for %%p in ("%DANG%") do set "THU=%%~dpp"
set "THU=%THU:~0,-1%"
for %%p in ("%THU%") do if /i "%%~nxp"=="Thu_vien" set "THU=%%~dpp"
if "%THU:~-1%"=="\" set "THU=%THU:~0,-1%"
echo   Trạng thái: Word đang dùng bản ở thư mục khác:
echo     "%THU%"
echo   Chọn 1 để chuyển sang bản trong thư mục này.
goto :eof
:tt_word_tat
echo   Trạng thái: Word đã tự tắt add-in. Chọn 1 để bật lại.
goto :eof
:tt_chua
echo   Trạng thái: chưa bật trong Word.
goto :eof

rem đọc giá trị mặc định (REG_SZ) của một khoá vào VAL; khoá không có thì VAL rỗng
:doc
set "VAL="
set "DONG="
for /f "delims=" %%l in ('reg query "%~1" /ve %VIEW% 2^>nul ^| find "REG_SZ"') do set "DONG=%%l"
if not defined DONG goto :eof
set "VAL=%DONG:*REG_SZ=%"
for /f "tokens=* delims= " %%v in ("%VAL%") do set "VAL=%%v"
goto :eof

:word_dang_mo
tasklist /fi "imagename eq WINWORD.EXE" /nh 2>nul | find /i "winword.exe" >nul
goto :eof

rem ------------------------------------------------------------ bật

:bat
set "LOI="
set "REL=0"
for /f "tokens=3" %%r in ('reg query "HKLM\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" /v Release %VIEW% 2^>nul ^| find "Release"') do set /a REL=%%r
if %REL% LSS 528040 (
  set "LOI=Máy chưa có .NET Framework 4.8. Hãy nhờ quản trị cài từ Windows Update."
  exit /b 1
)
if not exist "%LIB%\HnaVB.Loader32.dll" goto :bat_thieu
if defined OS64 if not exist "%LIB%\HnaVB.Loader64.dll" goto :bat_thieu
if "%DIR:~0,2%"=="\\" goto :bat_mang
net use %~d0 >nul 2>&1 && goto :bat_mang
call :bo_dau_tai
set "HONG="
if defined OS64 (
  call :ghi_lop "%LOP%" HnaVB.Loader64.dll
  call :ghi_lop "%LOP32%" HnaVB.Loader32.dll
) else (
  call :ghi_lop "%LOP%" HnaVB.Loader32.dll
)
call :ghi "%KADDIN%" /v FriendlyName /d "HNA Văn bản"
call :ghi "%KADDIN%" /v Description /d "Chuẩn hóa thể thức văn bản và kiểm tra chính tả tiếng Việt - HNA Soft"
call :ghi "%KADDIN%" /v LoadBehavior /t REG_DWORD /d 3
call :ghi "%KADDIN%" /v CommandLineSafe /t REG_DWORD /d 0
for %%v in (14.0 15.0 16.0) do call :phuc_hoi %%v
if defined HONG (
  set "LOI=Không ghi được vào registry của người dùng (HKCU). Máy có thể đang chặn reg.exe: hãy dùng gói HNA-VanBan-exe.zip (HNA-VanBan.exe) hoặc nhờ quản trị."
  exit /b 1
)
exit /b 0
:bat_thieu
set "LOI=Thiếu tệp trong thư mục Thu_vien. Hãy giải nén lại cả thư mục, không chạy thẳng trong tệp .zip."
exit /b 1
:bat_mang
set "LOI=Thư mục đang nằm trên ổ mạng, Word không nạp add-in từ đó. Hãy chép cả thư mục về ổ đĩa của máy rồi bật lại."
exit /b 1

rem khai báo hai lớp COM (add-in và khung bên phải) dưới một gốc, trỏ vào bộ nạp cùng số bit với Word
:ghi_lop
call :ghi_cls %1 "%CLS_ADDIN%" "%PROGID%" "HnaVB.Addin.Connect" %2
call :ghi_cls %1 "%CLS_PANE%" "%PANE%" "%PANE%" %2
goto :eof

:ghi_cls
reg delete "%~1\CLSID\%~2" /f %VIEW% >nul 2>&1
call :ghi "%~1\CLSID\%~2" /ve /d "%~4"
call :ghi "%~1\CLSID\%~2\InprocServer32" /ve /d "%LIB%\%~5"
call :ghi "%~1\CLSID\%~2\InprocServer32" /v ThreadingModel /d Both
call :ghi "%~1\CLSID\%~2\ProgId" /ve /d "%~3"
call :ghi "%~1\%~3" /ve /d "%~4"
call :ghi "%~1\%~3\CLSID" /ve /d "%~2"
goto :eof

:ghi
reg add %* /f %VIEW% >nul 2>&1 || set "HONG=1"
goto :eof

rem Word từng chặn chính add-in này (sau một lần Word sập): bỏ mục chặn của nó, các mục khác giữ nguyên.
rem Word 2013 trở lên: như bấm «Always enable this add-in» (Word hay tự tắt add-in khởi động quá 1 giây).
:phuc_hoi
set "RES=HKCU\Software\Microsoft\Office\%1\Word\Resiliency"
for /f "tokens=1,3" %%a in ('reg query "%RES%\DisabledItems" %VIEW% 2^>nul ^| find "REG_BINARY"') do call :bo_chan "%%a" "%%b"
if "%1"=="14.0" goto :eof
reg query "HKCU\Software\Microsoft\Office\%1\Word" %VIEW% >nul 2>&1 || goto :eof
call :ghi "%RES%\DoNotDisableAddinList" /v %PROGID% /t REG_DWORD /d 1
goto :eof

:bo_chan
rem «HnaVB.Loader» / «hnavb.loader» viết theo UTF-16
echo %~2| findstr /i "48006E006100560042002E004C006F006100640065007200 68006E006100760062002E006C006F006100640065007200" >nul || goto :eof
reg delete "%RES%\DisabledItems" /v %~1 /f %VIEW% >nul 2>&1
goto :eof

rem Gói .zip tải từ mạng: tệp giải nén mang dấu «tải từ Internet», .NET không nạp DLL có dấu này.
rem Đổi dấu thành «máy này» (ZoneId=0), chỉ với tệp đã có dấu và chỉ trong thư mục add-in.
:bo_dau_tai
for %%m in (Thu_vien OCR templates docs) do if exist "%DIR%\%%m\" call :bo_dau_thu_muc "%DIR%\%%m"
goto :eof

:bo_dau_thu_muc
for /r "%~1" %%f in (*) do call :bo_dau "%%f"
goto :eof

:bo_dau
(more < "%~1:Zone.Identifier") >nul 2>&1 || goto :eof
(echo [ZoneTransfer]& echo ZoneId=0)> "%~1:Zone.Identifier"
goto :eof

rem ------------------------------------------------------------ gỡ

:tat
for %%g in ("%LOP%" "%LOP32%") do (
  reg delete "%%~g\CLSID\%CLS_ADDIN%" /f %VIEW% >nul 2>&1
  reg delete "%%~g\CLSID\%CLS_PANE%" /f %VIEW% >nul 2>&1
  reg delete "%%~g\%PROGID%" /f %VIEW% >nul 2>&1
  reg delete "%%~g\%PANE%" /f %VIEW% >nul 2>&1
)
reg delete "%KADDIN%" /f %VIEW% >nul 2>&1
for %%v in (14.0 15.0 16.0) do reg delete "HKCU\Software\Microsoft\Office\%%v\Word\Resiliency\DoNotDisableAddinList" /v %PROGID% /f %VIEW% >nul 2>&1
exit /b 0
