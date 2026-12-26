# HNA Văn bản – add-in Word

Add-in COM cho Word 2010 trở lên (32-bit và 64-bit, .NET Framework 4.8): chuẩn hóa thể thức văn bản, OCR PDF / ảnh, chính tả tiếng Việt, từ điển riêng, biểu mẫu, mã QR, đọc số tiền. Chạy hoàn toàn trên máy.

## Đóng gói

Cần .NET SDK và Visual Studio có C++.

```powershell
.venv\Scripts\python.exe addin\dong_goi.py           # kiểm tra đồng bộ, dựng, chạy thử -> dist\HNA-VanBan-exe.zip, dist\HNA-VanBan-bat.zip
```

Bản portable, không có bộ cài: giải nén ra một thư mục trên ổ đĩa của máy, mở `HNA-VanBan.exe` rồi bấm **Bật trong Word**. Cửa sổ này tự tìm các bản Word trên máy (`TimWord.cs`; biến `HNA_WORD` ép danh sách để thử). Muốn bỏ thì bấm **Gỡ khỏi Word**: chỉ bỏ khai báo với Word, không xóa thư mục hay cấu hình; cần xóa hẳn thì tự xóa thư mục. Dòng lệnh: `HNA-VanBan.exe /bat`, `/tat` (không hiện cửa sổ).

Có hai gói, nội dung như nhau, chỉ khác tệp bật add-in: `HNA-VanBan-exe.zip` có `HNA-VanBan.exe`, `HNA-VanBan-bat.zip` có `Bat-Tat-HNA-VanBan.bat` thay cho nó. Máy cơ quan chặn chạy tệp .exe thì dùng gói .bat (menu: 1 bật, 2 gỡ, 4 chọn bản Word sẽ mở như ô chọn Word của `HNA-VanBan.exe`, nhớ chung tệp `%APPDATA%\HnaVB\word.txt`; dòng lệnh `/bat`, `/tat`, `/word` liệt kê các bản Word tìm thấy). Tệp này ghi đúng các khóa như `HNA-VanBan.exe`, chỉ dùng `reg.exe` có sẵn của Windows. OCR và kiểm tra chính tả chạy bằng tệp .exe riêng nên vẫn cần máy cho chạy .exe.

```text
HNA-VanBan\
  HNA-VanBan.exe    bật / tắt add-in trong Word (gói .exe)
  Bat-Tat-HNA-VanBan.bat   cùng việc, cho máy chặn chạy .exe (gói .bat)
  Thu_vien\         mọi DLL của add-in
  OCR\              app OCR tiếng Việt kèm theo
  templates\  SpellCheck\  docs\  licenses\
```

## Cấu trúc

| Thư mục | Nội dung |
|---|---|
| `src/HnaVB.Loader` | Bộ nạp C++ cho Word 32-bit và 64-bit; gốc AppDomain là thư mục giải nén, DLL tìm trong `Thu_vien` |
| `src/HnaVB.KhoiDong` | `HNA-VanBan.exe`: khai báo add-in với Word, trỏ vào chính thư mục đang chứa nó |
| `src/HnaVB.Addin` | Điểm vào COM, ribbon, bảng điều khiển |
| `src/HnaVB.Core`, `HnaVB.WordEngine` | Quy tắc thể thức; định dạng và dựng khối trong Word |
| `src/HnaVB.UI` | Giao diện WPF |
| `src/HnaVB.ChinhTa` | Tiến trình chính tả 64-bit dùng `dotnet/OcrCore`, nói chuyện với add-in bằng JSON qua stdin/stdout |
| `icon_ribbon` | Hình vẽ icon trên ribbon (`icons.js`); sửa xong chạy `ve_icon.py` để vẽ lại ảnh nhúng trong `src/HnaVB.Addin/icon` |
| `src/HnaVB.Core/HnaVB.Core.Calculation` | Phần tính của nút «Tính Toán»: đọc số kiểu Việt Nam, biểu thức, cộng và nhân trong bảng; không phụ thuộc Word. Nối với Word: `WordCalc.cs`, `RibbonCalc.cs` |
| `src/HnaVB.Addin/HnaVB.Addin/RibbonTron.cs` | Nhóm «Trộn Văn Bản»: chèn trường, thêm hàng mẫu và điều kiện lọc dòng của từng bảng, mở cửa sổ `HnaVB.UI.Merge/TronWindow.cs` (chọn cột tách văn bản, cột gom riêng của từng bảng); phần trộn là `HnaVB.Core.Merge/TronVanBan.cs`, không phụ thuộc Word. Tính năng của riêng add-in, app OCR không có |
| `kiem_tra_tron` | Kiểm thử phần trộn, chạy trong `kiem_tra_dong_bo.py`: DLL của add-in phải trộn ra giống `tron_van_ban.py` (bản viết lại độc lập, chỉ để đối chiếu) |
| `mau_tron` | Mẫu và danh sách để thử trộn, dữ liệu giả (dựng lại: `kiem_tra_tron\kiem_tra_tron.py --mau`) |
| `kiem_tra_tinh_toan.ps1` | Kiểm thử phần tính, chạy trong `kiem_tra_dong_bo.py` |
| `kiem_tra_addin.ps1` | Phần add-in của `kiem_tra_dong_bo.py` |
| `docs`, `templates`, `SpellCheck` | Hướng dẫn, biểu mẫu, dữ liệu đi kèm |

Add-in chạy tại chỗ; mã nguồn lấy thư mục gốc qua `Constants.InstallDirectory`. Cấu hình và từ điển riêng ở `%APPDATA%\HnaVB`, thay bản mới không mất.

## Dùng chung với app OCR

- **Cấu hình thể thức**: cùng định nghĩa `kieu_van_ban/kieu_co_san.json` (nhúng vào `HnaVB.Core.dll`), cùng tệp người dùng `%APPDATA%\HnaVB\kieu_van_ban\kieu_tu_tao.json`, cùng mã đọc / ghi (`dotnet/OcrCore/KieuVanBan.cs`) và cùng màn hình (`dotnet/KieuUI/KieuEditor.cs`). `KieuBridge.cs` đổi qua lại với `RulePackConfig` của engine: thêm thông số thì thêm một dòng vào `Map`. Word đang mở cũng nhận thay đổi từ app OCR trong nửa giây.
- **OCR**: gói add-in kèm nguyên app OCR .NET ở thư mục `OCR`. Nút «OCR PDF / Ảnh» mở nó với tham số `--word`; nút «Đưa vào Word» / «Chèn tại con trỏ» gửi tệp tạm cho add-in (`OcrBridge.cs` ↔ `dotnet/OcrApp/WordLink.cs`). Tiến trình chính tả nằm cùng thư mục, dùng chung thư viện và mô hình.
- Sửa một bản thì sửa cả ba (Python, .NET, add-in) rồi chạy `kiem_tra_dong_bo.py` – xem README ở thư mục gốc.

## Chạy độc lập

Add-in không phụ thuộc và không đụng tới add-in nào khác: tên, ProgID, CLSID, thư mục dữ liệu và dấu nhận biết trong tài liệu (`HNA_…`, lớp `DocMark`) đều riêng. Word nạp `HnaVB.Loader32.dll` / `HnaVB.Loader64.dll` (C++, `src/HnaVB.Loader`) thay cho `mscoree.dll` mà mọi add-in .NET dùng chung, nên:

- add-in .NET khác bị Word chặn không kéo theo add-in này;
- mã chạy trong AppDomain riêng, không lẫn thư viện hay giao diện WPF với add-in khác.

`HNA-VanBan.exe` (và `Bat-Tat-HNA-VanBan.bat`) chỉ ghi vài khóa của chính add-in trong HKCU (Word bắt buộc có khai báo này mới nạp add-in), không đổi thiết lập bảo mật của Word.

## Khi add-in không nạp được

Word không báo gì khi một add-in nạp hỏng (thiếu DLL, DLL bị phần mềm diệt virus cách ly hay bị chính sách máy chặn, thiếu
.NET Framework 4.8): nó chỉ tự tắt add-in. Hai tệp nhật ký trong `%APPDATA%\HnaVB` cho biết lý do:

- `loader.log` – bộ nạp (`HnaVB.Loader32/64.dll`) ghi một dòng cho mỗi lần nạp hỏng: thời điểm, bước hỏng, mã lỗi, Word 32 hay
  64-bit, thư mục đang nạp và lỗi của .NET. `HNA-VanBan.exe` hiện dòng cuối ngay dưới lời nhắc «Word đã tự tắt add-in».
- `hnavb_debug.log` – lỗi phát sinh khi add-in đã vào được Word (mục `[OnConnection]` là lỗi lúc kết nối).

Word từng sập và người dùng đồng ý tắt add-in thì Word ghi add-in vào danh sách chặn mà không đổi trạng thái «đang bật»;
cả `HNA-VanBan.exe` lẫn `Bat-Tat-HNA-VanBan.bat` đều nhận ra trường hợp này, báo «Word đã tự tắt add-in» và gỡ chặn khi bật lại.

## Lưu ý khi phát triển

- **Chỉ dùng hàm có từ Word 2010.** Kiểu Word nhúng trong mã là bản 2013; gọi hàm không có trong Word 2010 làm sập Word, `try/catch` không bắt được. `Window.Hwnd` là một hàm như vậy: luôn lấy qua `WordWindow.Hwnd()`. Hàm mới hơn phải được chặn bằng `WordWindow.MajorVersion()` và tách ra hàm riêng `NoInlining`.
- Word tự chọn lại điểm neo của hình trong bảng: xem `PlaceOnPageIfAnchorLeftCell`.
- Đổi CLSID hay tên lớp thì sửa cả `loader.cpp`, `HnaVB.KhoiDong/DangKy.cs` và thuộc tính `Guid` trong mã.
- Chính tả và OCR cần Windows 64-bit (Word 32-bit hay 64-bit đều được). Các chức năng khác chạy cả trên Windows 32-bit.

Đã thử: Word 2010 32-bit, Word 2013 64-bit.
