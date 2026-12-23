@echo off
rem HNA Van ban - bat / tat add-in trong Word ma khong can chay tep .exe nao cua goi.
rem Lam dung viec cua HNA-VanBan.exe: chi ghi, xoa cac khoa cua chinh add-in trong HKCU, khong can quyen quan tri.
rem Dong lenh: /bat (bat), /tat (go khoi Word) - lam ngay, ma thoat 0 xong, 1 loi; /word: liet ke cac ban Word tim thay.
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
rem Công cụ của Windows gọi theo đường dẫn đầy đủ: máy có find, sort khác đứng trước trong PATH (Git, Cygwin) vẫn chạy đúng.
rem Không đặt biến tên MORE: more.com đọc biến MORE làm tham số.
set "SYS=%SystemRoot%\System32"
set "REG=%SYS%\reg.exe"
set "FIND=%SYS%\find.exe"
set "FINDSTR=%SYS%\findstr.exe"
set "TASKLIST=%SYS%\tasklist.exe"
set "MORE_COM=%SYS%\more.com"
rem «HnaVB.Loader» / «hnavb.loader» viết theo UTF-16, dạng hex như reg query in ra: mục Word chặn add-in này trong Resiliency\DisabledItems
set "CHAN_HEX=48006E006100560042002E004C006F006100640065007200 68006E006100760062002E006C006F006100640065007200"

if /i "%~1"=="/bat" goto :dong_bat
if /i "%~1"=="/tat" goto :dong_tat
if /i "%~1"=="/word" goto :dong_word
title HNA Văn bản
echo.
echo   Đang tìm Word trên máy...
call :tim_word

:menu
cls
echo.
echo   HNA VĂN BẢN - add-in cho Word 2010 trở lên
echo   HNA Soft - Nguyễn Hoài Nam
echo   ------------------------------------------------------------
call :trang_thai
call :hien_word
echo.
echo   1. Bật trong Word (dùng bản trong thư mục này)
echo   2. Gỡ khỏi Word (không xoá tệp nào)
echo   3. Mở hướng dẫn
echo   4. Chọn bản Word sẽ mở
echo   0. Thoát
echo.
choice /c 12340 /n /m "  Bấm số để chọn: "
if errorlevel 5 goto :eof
if errorlevel 4 goto :menu_word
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
if %HW_N%==0 goto :mb_word_nao
if not "%HW_UC%"=="1" goto :mb_word_cu
choice /c CK /n /m "  Mở %HW_TC% ngay? Bấm C (có) hoặc K (không): "
if errorlevel 2 goto :menu_dung
call :thu_muc_tai_lieu
start "" /d "%HW_TL%" "%HW_PC%"
if errorlevel 1 echo   Không tự mở được Word: hãy mở Word như thường ngày.
goto :eof
:mb_word_cu
echo   %HW_TC% không chạy được add-in, cần Word 2010 trở lên: hãy mở bản Word mới hơn,
echo   hoặc chọn 4 để chỉ tới bản đó.
goto :menu_dung
:mb_word_nao
choice /c CK /n /m "  Mở Word ngay? Bấm C (có) hoặc K (không): "
if errorlevel 2 goto :menu_dung
start "" winword.exe
if errorlevel 1 echo   Không tự mở được Word: hãy mở Word như thường ngày.
goto :eof

:menu_word
cls
echo.
echo   CHỌN BẢN WORD SẼ MỞ SAU KHI BẬT
echo   ------------------------------------------------------------
if %HW_N%==0 echo   Chưa tìm thấy Word trên máy.
set "HW_PHIM="
for /l %%i in (1,1,%HW_N%) do call :mw_dong %%i
echo.
if %HW_N% GTR 1 echo   Add-in chạy được ở mọi bản từ Word 2010 trở lên. Dấu * là bản đang chọn.
echo   N. Tự chỉ tới tệp WINWORD.EXE
echo   0. Quay lại
echo.
choice /c %HW_PHIM%N0 /n /m "  Bấm để chọn: "
set /a HW_L=%errorlevel%
set /a HW_Q=HW_N+1
if %HW_L%==%HW_Q% goto :mw_nhap
if %HW_L% GTR %HW_Q% goto :menu
set "HW_C=%HW_L%"
call :tw_dat
call :nho_word
goto :menu

:mw_dong
set "HW_PHIM=%HW_PHIM%%1"
set "HW_DAU= "
if "%1"=="%HW_C%" set "HW_DAU=*"
call set "HW_Q=%%HW_T%1%%"
call set "HW_Q2=%%HW_D%1%%"
call set "HW_Q3=%%HW_U%1%%"
if not "%HW_Q3%"=="1" set "HW_Q=%HW_Q% - không dùng được, cần Word 2010 trở lên"
echo  %HW_DAU% %1. %HW_Q%
echo        %HW_Q2%
goto :eof

:mw_nhap
echo.
echo   Cách tìm: mở Start, gõ «Word», bấm chuột phải vào Word, chọn «Open file location»
echo   - Mở vị trí tệp; ở cửa sổ hiện ra lại bấm chuột phải vào Word, chọn mục đó lần nữa.
echo   Tệp cần tìm tên là WINWORD.EXE: kéo thả tệp đó vào cửa sổ này hoặc gõ đường dẫn, rồi Enter.
echo   Để trống rồi Enter để quay lại.
set "HW_X="
set /p "HW_X=  WINWORD.EXE: "
if not defined HW_X goto :menu_word
call :chuan
if defined HW_X goto :mw_nhap_ok
echo   Đó không phải tệp Word. Hãy chỉ đúng tệp tên WINWORD.EXE.
goto :mw_nhap
:mw_nhap_ok
set "HW_PC=%HW_X%"
call :nho_word
call :tim_word
goto :menu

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
if not errorlevel 1 exit /b 0
rem không đặt trong khối ( ): lời báo có dấu ngoặc đơn sẽ làm vỡ khối
echo %LOI% 1>&2
exit /b 1

:dong_tat
call :tat
exit /b 0

:dong_word
call :tim_word
for /l %%i in (1,1,%HW_N%) do call :mw_dong %%i
call :hien_word
exit /b 0

rem ------------------------------------------------------------ trạng thái

:trang_thai
call :doc "%LOP%\CLSID\%CLS_ADDIN%\InprocServer32"
set "DANG=%VAL%"
set "NAP="
"%REG%" query "%KADDIN%" /v LoadBehavior %VIEW% 2>nul | "%FIND%" "0x3" >nul && set "NAP=1"
rem Word chặn hẳn add-in sau một lần Word sập: LoadBehavior vẫn là 3 nhưng Word không nạp
for %%v in (14.0 15.0 16.0) do "%REG%" query "HKCU\Software\Microsoft\Office\%%v\Word\Resiliency\DisabledItems" %VIEW% 2>nul | "%FINDSTR%" /i "%CHAN_HEX%" >nul && set "NAP="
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
for /f "delims=" %%l in ('^""%REG%" query "%~1" /ve %VIEW% 2^>nul ^| "%FIND%" "REG_SZ"^"') do set "DONG=%%l"
if not defined DONG goto :eof
set "VAL=%DONG:*REG_SZ=%"
for /f "tokens=* delims= " %%v in ("%VAL%") do set "VAL=%%v"
goto :eof

:word_dang_mo
"%TASKLIST%" /fi "imagename eq WINWORD.EXE" /nh 2>nul | "%FIND%" /i "winword.exe" >nul
goto :eof

:hien_word
if %HW_N%==0 goto :hw_khong
echo   Word sẽ mở: %HW_TC%
echo     %HW_DC%
if not "%HW_UC%"=="1" echo   Add-in cần Word 2010 trở lên. Máy còn bản Word mới hơn thì chọn 4 để chỉ tới bản đó.
goto :eof
:hw_khong
echo   Word: chưa tìm thấy trên máy. Vẫn bật được, rồi mở Word như thường ngày;
echo   hoặc chọn 4 để chỉ tới tệp WINWORD.EXE.
goto :eof

rem ------------------------------------------------------------ tìm Word
rem Như TimWord.cs của HNA-VanBan.exe: tìm các bản Word trên máy qua tệp đã chọn lần trước (%APPDATA%\HnaVB\word.txt,
rem dùng chung với HNA-VanBan.exe), khai báo của Office, App Paths, Click-to-Run, thư mục quen thuộc và khai báo COM.
rem Bản sẽ mở: bản đã chọn lần trước, rồi bản đang mở tệp .docx, rồi bản mới nhất (chỉ bản Word 2010 trở lên).
rem Kết quả: HW_N bản, xếp bản mới trước; HW_P<i> tệp, HW_T<i> tên, HW_D<i> thư mục, HW_S<i> số bản (14 = Word 2010),
rem HW_U<i> 1 nếu dùng được; HW_C bản sẽ mở (0: chưa tìm thấy), HW_PC / HW_TC / HW_DC / HW_UC của bản đó.
rem Biến HNA_WORD (thử nghiệm, quản trị): danh sách tệp WINWORD.EXE cách nhau dấu |, dùng thay cho việc tự tìm.
:tim_word
for /f "delims==" %%v in ('set HW_ 2^>nul') do set "%%v="
set "HW_N=0"
set "HW_C=0"
set "HW_TEP=%APPDATA%\HnaVB\word.txt"
set "HW_86=%ProgramFiles(x86)%\"
set "HW_64=%ProgramW6432%\"
set "HW_VS=64 32"
if not defined OS64 set "HW_VS=0"
if exist "%HW_TEP%" for /f "usebackq delims=" %%a in ("%HW_TEP%") do if not defined HW_NHO set "HW_NHO=%%a"
if defined HNA_WORD goto :tw_env
set "HW_X=%HW_NHO%"
call :them
for %%g in (HKCU HKLM) do for %%w in (%HW_VS%) do call :tw_reg %%g %%w
for %%f in ("%ProgramW6432%" "%ProgramFiles%" "%ProgramFiles(x86)%") do if not "%%~f"=="" if exist "%%~f\" call :tw_pf "%%~f"
for %%g in (HKCU HKLM) do for %%w in (%HW_VS%) do call :tw_com %%g %%w
goto :tw_chon

:tw_env
set "HW_R=%HNA_WORD%"
:tw_env_1
if not defined HW_R goto :tw_chon
set "HW_X="
set "HW_R0=%HW_R%"
for /f "tokens=1* delims=|" %%a in ("%HW_R%") do (
  set "HW_X=%%a"
  set "HW_R=%%b"
)
if "%HW_R%"=="%HW_R0%" set "HW_R="
call :them
goto :tw_env_1

:tw_chon
set "HW_X=%HW_NHO%"
call :chuan
set "HW_KN=%HW_K%"
set "HW_KD="
if defined HNA_WORD goto :tw_chon_1
set "HW_AS="
set "HW_X="
for /f "tokens=2 delims==" %%a in ('assoc .docx 2^>nul') do set "HW_AS=%%a"
if defined HW_AS for /f "tokens=1,* delims==" %%a in ('ftype %HW_AS% 2^>nul') do set "HW_X=%%b"
call :chuan
set "HW_KD=%HW_K%"
:tw_chon_1
if defined HW_KN for /l %%i in (1,1,%HW_N%) do call :tw_khop %%i "%HW_KN%"
if defined HW_KD for /l %%i in (1,1,%HW_N%) do call :tw_khop %%i "%HW_KD%"
for /l %%i in (1,1,%HW_N%) do call :tw_khop %%i ""
if %HW_C%==0 if %HW_N% GTR 0 set "HW_C=1"
call :tw_dat
goto :eof

:tw_khop
if not %HW_C%==0 goto :eof
call set "HW_Q=%%HW_U%1%%"
if not "%HW_Q%"=="1" goto :eof
call set "HW_Q=%%HW_K%1%%"
if "%~2"=="" set "HW_Q="
if /i "%HW_Q%"=="%~2" set "HW_C=%1"
goto :eof

:tw_dat
set "HW_PC="
set "HW_TC="
set "HW_DC="
set "HW_UC="
if %HW_C%==0 goto :eof
call set "HW_PC=%%HW_P%HW_C%%%"
call set "HW_TC=%%HW_T%HW_C%%%"
call set "HW_DC=%%HW_D%HW_C%%%"
call set "HW_UC=%%HW_U%HW_C%%%"
goto :eof

rem nhớ bản Word sẽ mở, cùng tệp với HNA-VanBan.exe
:nho_word
if not defined HW_PC goto :eof
if not exist "%APPDATA%\HnaVB\" md "%APPDATA%\HnaVB" 2>nul
>"%HW_TEP%" echo(%HW_PC%
goto :eof

:tw_reg
set "HW_V="
if not "%2"=="0" set "HW_V=/reg:%2"
call :tw_doc "%1\Software\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe" /ve
call :them
for %%v in (12 14 15 16) do call :tw_root %1 %%v
call :tw_doc "%1\Software\Microsoft\Office\ClickToRun\Configuration" /v InstallationPath
if defined HW_X call :tw_c2r
goto :eof

:tw_root
call :tw_doc "%1\Software\Microsoft\Office\%2.0\Word\InstallRoot" /v Path
if not defined HW_X goto :eof
if "%HW_X:~-1%"=="\" set "HW_X=%HW_X:~0,-1%"
set "HW_X=%HW_X%\WINWORD.EXE"
set "HW_VH=%2"
call :them
set "HW_VH="
goto :eof

:tw_c2r
set "HW_G=%HW_X%"
if "%HW_G:~-1%"=="\" set "HW_G=%HW_G:~0,-1%"
for %%v in (15 16) do call :them_p "%HW_G%\root\Office%%v\WINWORD.EXE"
goto :eof

:tw_pf
for /d %%d in ("%~1\Microsoft Office*") do for /l %%v in (12,1,20) do (
  call :them_p "%%~d\Office%%v\WINWORD.EXE"
  call :them_p "%%~d\root\Office%%v\WINWORD.EXE"
)
goto :eof

:tw_com
set "HW_V="
if not "%2"=="0" set "HW_V=/reg:%2"
call :tw_doc "%1\Software\Classes\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32" /ve
call :them
goto :eof

rem đọc một giá trị chuỗi của khoá vào HW_X (rỗng nếu không có); %HW_V%: /reg:64, /reg:32 hoặc rỗng
:tw_doc
set "HW_X="
set "HW_LN="
for /f "delims=" %%l in ('^""%REG%" query "%~1" %2 %3 %HW_V% 2^>nul ^| "%FINDSTR%" /c:"REG_SZ" /c:"REG_EXPAND_SZ"^"') do set "HW_LN=%%l"
if not defined HW_LN goto :eof
set "HW_X=%HW_LN:*_SZ=%"
for /f "tokens=* delims= " %%v in ("%HW_X%") do set "HW_X=%%v"
call set "HW_X=%HW_X%"
goto :eof

:them_p
set "HW_X=%~1"
if exist "%HW_X%" goto :them
goto :eof

rem thêm HW_X vào danh sách nếu đúng là WINWORD.EXE và chưa có (so theo tên ngắn: khai báo của Office hay dùng C:\PROGRA~1)
:them
if %HW_N% GEQ 9 goto :eof
call :chuan
if not defined HW_X goto :eof
set "HW_TRUNG="
for /l %%i in (1,1,%HW_N%) do call :tw_trung %%i
if defined HW_TRUNG goto :eof
rem số bản theo tên thư mục OfficeNN (Click-to-Run: root\OfficeNN), không có thì theo khoá InstallRoot
set "HW_SN="
set "HW_F="
for %%d in ("%HW_O:~0,-1%") do set "HW_F=%%~nxd"
if /i "%HW_F:~0,6%"=="Office" set "HW_SN=%HW_F:~6%"
if not defined HW_SN goto :them_so
echo %HW_SN%| "%FINDSTR%" /r "^[0-9][0-9]*$" >nul || set "HW_SN="
:them_so
if not defined HW_SN set "HW_SN=%HW_VH%"
if not defined HW_SN set "HW_SN=0"
set "HW_TN=Word %HW_SN%"
if %HW_SN%==0 set "HW_TN=Word"
if %HW_SN%==12 set "HW_TN=Word 2007"
if %HW_SN%==14 set "HW_TN=Word 2010"
if %HW_SN%==15 set "HW_TN=Word 2013"
if %HW_SN% GEQ 16 set "HW_TN=Word 2016 trở lên"
set "HW_UN=0"
if %HW_SN% GEQ 14 set "HW_UN=1"
if %HW_SN%==0 set "HW_UN=1"
rem số bit theo thư mục cài: Program Files (x86) là Word 32-bit
set "HW_BN= (32-bit)"
if defined OS64 call :tw_bit
set "HW_TN=%HW_TN%%HW_BN%"
rem chèn theo số bản, bản mới trước
set "HW_SK=%HW_SN%"
if %HW_SK%==0 set "HW_SK=1"
set /a HW_J=HW_N+1
set "HW_JX="
for /l %%i in (1,1,%HW_N%) do call :tw_vi %%i
if defined HW_JX set "HW_J=%HW_JX%"
for /l %%i in (%HW_N%,-1,%HW_J%) do call :tw_doi %%i
set "HW_P%HW_J%=%HW_X%"
set "HW_K%HW_J%=%HW_K%"
set "HW_D%HW_J%=%HW_O:~0,-1%"
set "HW_T%HW_J%=%HW_TN%"
set "HW_S%HW_J%=%HW_SN%"
set "HW_U%HW_J%=%HW_UN%"
set /a HW_N+=1
goto :eof

:tw_bit
set "HW_BN="
call set "HW_Z=%%HW_X:%HW_86%=%%"
if not "%HW_Z%"=="%HW_X%" goto :tw_bit_32
call set "HW_Z=%%HW_X:%HW_64%=%%"
if not "%HW_Z%"=="%HW_X%" set "HW_BN= (64-bit)"
goto :eof
:tw_bit_32
set "HW_BN= (32-bit)"
goto :eof

:tw_trung
call set "HW_Q=%%HW_K%1%%"
if /i "%HW_Q%"=="%HW_K%" set "HW_TRUNG=1"
goto :eof

:tw_vi
if defined HW_JX goto :eof
call set "HW_Q=%%HW_S%1%%"
if %HW_Q%==0 set "HW_Q=1"
if %HW_Q% LSS %HW_SK% set "HW_JX=%1"
goto :eof

:tw_doi
set /a HW_J2=%1+1
call set "HW_P%HW_J2%=%%HW_P%1%%"
call set "HW_K%HW_J2%=%%HW_K%1%%"
call set "HW_D%HW_J2%=%%HW_D%1%%"
call set "HW_T%HW_J2%=%%HW_T%1%%"
call set "HW_S%HW_J2%=%%HW_S%1%%"
call set "HW_U%HW_J2%=%%HW_U%1%%"
goto :eof

rem HW_X (có thể kèm ngoặc kép, tham số, hay chỉ là thư mục) -> đường dẫn đầy đủ tới WINWORD.EXE; HW_K tên ngắn, HW_O thư mục.
rem Không phải tệp WINWORD.EXE có thật thì HW_X rỗng.
:chuan
set "HW_K="
set "HW_O="
if not defined HW_X goto :eof
set "HW_X=%HW_X:"=%"
if not defined HW_X goto :eof
for /f "tokens=* delims= " %%a in ("%HW_X%") do set "HW_X=%%a"
if not defined HW_X goto :eof
if exist "%HW_X%\WINWORD.EXE" set "HW_X=%HW_X%\WINWORD.EXE"
set "HW_X=%HW_X:.exe=.exe|%"
for /f "tokens=1 delims=|" %%a in ("%HW_X%") do set "HW_X=%%a"
call :dai
set "HW_X2=%HW_X%"
set "HW_X="
for %%p in ("%HW_X2%") do if exist "%%~fp" if /i "%%~nxp"=="WINWORD.EXE" (
  set "HW_X=%%~fp"
  set "HW_K=%%~sp"
  set "HW_O=%%~dpp"
)
if not defined HW_X goto :eof
set "HW_X=%HW_X:~0,-11%WINWORD.EXE"
goto :eof

rem đổi tên ngắn kiểu C:\PROGRA~2\MICROS~2 (khai báo của Office hay dùng) sang tên dài để hiện và nhận ra số bit
:dai
echo %HW_X%| "%FIND%" "~" >nul || goto :eof
set "HW_RS=%HW_X:\=|%"
set "HW_AC="
:dai_1
if not defined HW_RS goto :dai_xong
set "HW_C1="
set "HW_R0=%HW_RS%"
for /f "tokens=1* delims=|" %%a in ("%HW_RS%") do (
  set "HW_C1=%%a"
  set "HW_RS=%%b"
)
if "%HW_RS%"=="%HW_R0%" set "HW_RS="
if not defined HW_C1 goto :dai_1
if defined HW_AC goto :dai_2
set "HW_AC=%HW_C1%"
goto :dai_1
:dai_2
echo %HW_C1%| "%FIND%" "~" >nul || goto :dai_3
for /d %%n in ("%HW_AC%\%HW_C1%?") do set "HW_C1=%%~nxn"
:dai_3
set "HW_AC=%HW_AC%\%HW_C1%"
goto :dai_1
:dai_xong
if defined HW_AC set "HW_X=%HW_AC%"
goto :eof

:thu_muc_tai_lieu
set "HW_V="
call :tw_doc "HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders" /v Personal
if not defined HW_X set "HW_X=%USERPROFILE%"
if not exist "%HW_X%\" set "HW_X=%USERPROFILE%"
set "HW_TL=%HW_X%"
goto :eof

rem ------------------------------------------------------------ bật

:bat
set "LOI="
rem reg.exe bị chặn (chính sách của máy, AppLocker) thì mọi lệnh đọc registry đều rỗng: báo đúng nguyên nhân, không đổ cho .NET
"%REG%" query "HKCU\Software" %VIEW% >nul 2>&1 || goto :bat_chan
set "REL=0"
for /f "tokens=3" %%r in ('^""%REG%" query "HKLM\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" /v Release %VIEW% 2^>nul ^| "%FIND%" "Release"^"') do set /a REL=%%r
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
if defined HONG goto :bat_chan
exit /b 0
:bat_chan
set "LOI=Không ghi được vào registry của người dùng (HKCU). Máy có thể đang chặn reg.exe: hãy dùng gói HNA-VanBan-exe.zip (HNA-VanBan.exe) hoặc nhờ quản trị."
exit /b 1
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
"%REG%" delete "%~1\CLSID\%~2" /f %VIEW% >nul 2>&1
call :ghi "%~1\CLSID\%~2" /ve /d "%~4"
call :ghi "%~1\CLSID\%~2\InprocServer32" /ve /d "%LIB%\%~5"
call :ghi "%~1\CLSID\%~2\InprocServer32" /v ThreadingModel /d Both
call :ghi "%~1\CLSID\%~2\ProgId" /ve /d "%~3"
call :ghi "%~1\%~3" /ve /d "%~4"
call :ghi "%~1\%~3\CLSID" /ve /d "%~2"
goto :eof

:ghi
"%REG%" add %* /f %VIEW% >nul 2>&1 || set "HONG=1"
goto :eof

rem Word từng chặn chính add-in này (sau một lần Word sập): bỏ mục chặn của nó, các mục khác giữ nguyên.
rem Word 2013 trở lên: như bấm «Always enable this add-in» (Word hay tự tắt add-in khởi động quá 1 giây).
:phuc_hoi
set "RES=HKCU\Software\Microsoft\Office\%1\Word\Resiliency"
for /f "tokens=1,3" %%a in ('^""%REG%" query "%RES%\DisabledItems" %VIEW% 2^>nul ^| "%FIND%" "REG_BINARY"^"') do call :bo_chan "%%a" "%%b"
if "%1"=="14.0" goto :eof
"%REG%" query "HKCU\Software\Microsoft\Office\%1\Word" %VIEW% >nul 2>&1 || goto :eof
call :ghi "%RES%\DoNotDisableAddinList" /v %PROGID% /t REG_DWORD /d 1
goto :eof

:bo_chan
echo %~2| "%FINDSTR%" /i "%CHAN_HEX%" >nul || goto :eof
"%REG%" delete "%RES%\DisabledItems" /v %~1 /f %VIEW% >nul 2>&1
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
("%MORE_COM%" < "%~1:Zone.Identifier") >nul 2>&1 || goto :eof
(echo [ZoneTransfer]& echo ZoneId=0)> "%~1:Zone.Identifier"
goto :eof

rem ------------------------------------------------------------ gỡ

:tat
for %%g in ("%LOP%" "%LOP32%") do (
  "%REG%" delete "%%~g\CLSID\%CLS_ADDIN%" /f %VIEW% >nul 2>&1
  "%REG%" delete "%%~g\CLSID\%CLS_PANE%" /f %VIEW% >nul 2>&1
  "%REG%" delete "%%~g\%PROGID%" /f %VIEW% >nul 2>&1
  "%REG%" delete "%%~g\%PANE%" /f %VIEW% >nul 2>&1
)
"%REG%" delete "%KADDIN%" /f %VIEW% >nul 2>&1
for %%v in (14.0 15.0 16.0) do "%REG%" delete "HKCU\Software\Microsoft\Office\%%v\Word\Resiliency\DoNotDisableAddinList" /v %PROGID% /f %VIEW% >nul 2>&1
exit /b 0
