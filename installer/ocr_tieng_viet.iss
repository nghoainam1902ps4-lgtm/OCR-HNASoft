; Bộ cài app OCR tiếng Việt (PDF / ảnh -> Word).
; Biên dịch bằng:  .venv\Scripts\python.exe installer\build_installer.py
; (script đó gom file vào build\stage rồi gọi ISCC với file này).
;
; Cài sẵn app, Python và Tesseract cùng dữ liệu tiếng Việt (vie, vie_agri): cài không cần mạng.
; Vintern (thư viện PyTorch/transformers ~240 MB + model 3,5 GB) không nằm trong bộ cài;
; trong app có nút «Tải Vintern» (danh sách wheel ở vintern_wheels.json, xem vintern_libs.py).
; Cài cho riêng tài khoản đang dùng (PrivilegesRequired=lowest): không cần quyền quản trị, không hiện UAC.

#define AppName "OCR tiếng Việt"
#define AppVersion "1.0.10"
#define Stage "..\build\stage"

[Setup]
AppId={{BF052983-E4FE-432D-9215-EC69F1E0E8EB}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
VersionInfoVersion={#AppVersion}.0
VersionInfoDescription=Bộ cài {#AppName} (PDF / ảnh sang Word)
; Cài cho riêng tài khoản đang dùng, không cần quyền quản trị
PrivilegesRequired=lowest
; Không cho chọn "cài cho mọi người dùng" (lựa chọn đó mới đòi quyền quản trị)
PrivilegesRequiredOverridesAllowed=
DefaultDirName={autopf}\OCR-TiengViet
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
DisableWelcomePage=no
AllowNoIcons=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0
OutputBaseFilename=OCR-TiengViet-Setup
SetupIconFile=..\static\app.ico
UninstallDisplayIcon={app}\static\app.ico
UninstallDisplayName={#AppName}
WizardStyle=modern
; Nén mạnh nhất: từ điển 256 MB (máy cài cần ~256 MB RAM lúc giải nén, máy đóng gói cần ~3 GB lúc nén)
Compression=lzma2/ultra64
LZMADictionarySize=262144
LZMANumFastBytes=273
SolidCompression=yes
LZMAUseSeparateProcess=yes
LZMANumBlockThreads=4

[Tasks]
Name: "desktopicon"; Description: "Tạo biểu tượng trên màn hình Desktop"; GroupDescription: "Lối tắt:"

[Dirs]
Name: "{app}\outputs"
Name: "{app}\models"

[Files]
Source: "{#Stage}\app\*"; DestDir: "{app}"; Flags: recursesubdirs createallsubdirs ignoreversion
Source: "{#Stage}\runtime\*"; DestDir: "{app}\runtime"; Flags: recursesubdirs createallsubdirs ignoreversion
Source: "{#Stage}\sp-core\*"; DestDir: "{app}\runtime\Lib\site-packages"; Flags: recursesubdirs createallsubdirs ignoreversion
Source: "{#Stage}\tesseract\*"; DestDir: "{app}\tools\tesseract"; Flags: recursesubdirs createallsubdirs ignoreversion
Source: "{#Stage}\tessdata\*"; DestDir: "{app}\models\tessdata_best"; Flags: ignoreversion

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\runtime\python.exe"; Parameters: """{app}\app.py"""; WorkingDir: "{app}"; IconFilename: "{app}\static\app.ico"; Comment: "Mở app OCR (PDF / ảnh sang Word)"
Name: "{group}\File Word đã xuất"; Filename: "{app}\outputs"
Name: "{group}\Gỡ cài đặt {#AppName}"; Filename: "{app}\go_cai_dat.bat"; WorkingDir: "{app}"; Comment: "Gỡ app và các model đã tải"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\runtime\python.exe"; Parameters: """{app}\app.py"""; WorkingDir: "{app}"; IconFilename: "{app}\static\app.ico"; Tasks: desktopicon

[Run]
Filename: "{app}\runtime\python.exe"; Parameters: """{app}\app.py"""; WorkingDir: "{app}"; Description: "Mở {#AppName} ngay"; Flags: postinstall nowait skipifsilent

[UninstallDelete]
; Những thứ sinh ra sau khi cài. Thư mục outputs (file Word của người dùng) được giữ lại.
Type: filesandordirs; Name: "{app}\models"
Type: filesandordirs; Name: "{app}\vintern_libs"
Type: filesandordirs; Name: "{app}\vintern_libs.tmp"
Type: filesandordirs; Name: "{app}\runtime"
Type: filesandordirs; Name: "{app}\tools"
Type: filesandordirs; Name: "{app}\uploads"
Type: filesandordirs; Name: "{app}\__pycache__"

[Messages]
SetupWindowTitle=Cài đặt - %1
ButtonBack=< &Quay lại
ButtonNext=&Tiếp >
ButtonInstall=&Cài đặt
ButtonCancel=Huỷ
ButtonFinish=&Hoàn tất
ButtonBrowse=&Chọn...
ExitSetupTitle=Thoát cài đặt
ExitSetupMessage=Chưa cài xong. Nếu thoát bây giờ, chương trình sẽ không được cài.%n%nBạn có thể chạy lại bộ cài vào lúc khác.%n%nThoát cài đặt?
WelcomeLabel1=Cài đặt [name]
ClickNext=Bấm Tiếp để tiếp tục, hoặc Huỷ để thoát.
WelcomeLabel2=Bộ cài sẽ cài [name/ver] vào máy: app chuyển file PDF và ảnh thành file Word bằng OCR, chạy hoàn toàn trên máy (chỉ dùng CPU).%n%nTesseract có sẵn trong bộ cài, cài và dùng không cần mạng. Muốn dùng thêm Vintern (khoảng 4 GB), bấm «Tải Vintern» trong app.%n%nBộ cài không cần quyền quản trị.
WizardSelectDir=Chọn nơi cài
SelectDirDesc=Cài [name] vào thư mục nào?
SelectDirLabel3=Bộ cài sẽ đặt [name] vào thư mục dưới đây.
SelectDirBrowseLabel=Bấm Tiếp để tiếp tục. Muốn đổi thư mục, bấm Chọn.
DiskSpaceGBLabel=Cần ít nhất [gb] GB dung lượng trống.
DiskSpaceMBLabel=Cần ít nhất [mb] MB dung lượng trống.
WizardSelectTasks=Tuỳ chọn thêm
SelectTasksDesc=Bộ cài nên làm thêm việc gì?
SelectTasksLabel2=Chọn việc muốn bộ cài làm thêm khi cài [name], rồi bấm Tiếp.
WizardReady=Sẵn sàng cài đặt
ReadyLabel1=Bộ cài đã sẵn sàng cài [name] vào máy.
ReadyLabel2a=Bấm Cài đặt để bắt đầu, hoặc Quay lại để xem và đổi lựa chọn.
ReadyLabel2b=Bấm Cài đặt để bắt đầu.
ReadyMemoDir=Nơi cài:
ReadyMemoGroup=Thư mục trong Start menu:
ReadyMemoTasks=Tuỳ chọn thêm:
WizardPreparing=Chuẩn bị cài đặt
WizardInstalling=Đang cài đặt
InstallingLabel=Vui lòng chờ trong lúc bộ cài đưa [name] vào máy.
FinishedHeadingLabel=Đã cài xong [name]
FinishedLabelNoIcons=[name] đã được cài vào máy.
FinishedLabel=[name] đã được cài vào máy. Mở app bằng biểu tượng trong Start menu hoặc trên Desktop. Khi app chạy, một cửa sổ nền đen sẽ hiện ra; đóng cửa sổ đó là tắt app.
ClickFinish=Bấm Hoàn tất để đóng bộ cài.
StatusExtractFiles=Đang chép file...
StatusRunProgram=Đang hoàn tất cài đặt...
ConfirmUninstall=Bạn có chắc muốn gỡ %1 cùng các model đã tải không? (File Word trong thư mục outputs được giữ lại.)
UninstalledAll=Đã gỡ %1 khỏi máy.
