# OCR tiếng Việt – PDF / Ảnh → Word, Excel (chạy CPU)

Web app nhỏ để thử và so sánh OCR tiếng Việt. Đưa file PDF hoặc ảnh vào, app nhận dạng từng trang rồi xuất ra file Word (.docx) hoặc Excel (.xlsx).
Mọi thứ chạy trên máy, không gửi dữ liệu ra ngoài.

Kho này có ba chương trình: app OCR bản Python (tài liệu dưới đây), [app OCR bản .NET](#bản-net-framework-tuỳ-chọn-không-cần-python) và [add-in Word «HNA Văn bản»](addin/README.md). Tải bản dựng sẵn ở trang [Releases](https://github.com/nghoainam1902ps4-lgtm/OCR-HNASoft/releases).

Model chọn được trong ô **Model OCR**:

| Model | Đặc điểm |
|---|---|
| [Vintern-1B-v3_5](https://huggingface.co/5CD-AI/Vintern-1B-v3_5) | Mô hình ngôn ngữ–thị giác. Khoảng 1 phút/trang. Dựng lại được bảng, tự gộp dòng thành đoạn. |
| Tesseract 5 + [tessdata_best](https://github.com/tesseract-ocr/tessdata_best) (`vie`) | OCR truyền thống (LSTM). Khoảng 1–2 giây/trang. Giữ đúng vị trí dòng trên trang, bảng ra thành các dòng chữ. |

## Mở app

Bấm đúp **`run_app.bat`**. Trình duyệt tự mở <http://127.0.0.1:8686>. Tắt app: đóng cửa sổ dòng lệnh (hoặc Ctrl+C).

Chạy tay:

```
.venv\Scripts\python.exe app.py
```

## Cách dùng

1. Kéo thả (hoặc bấm chọn) file PDF / PNG / JPG / BMP / WEBP / TIFF – chọn được nhiều file.
2. Chọn model, chỉnh tuỳ chọn nếu cần rồi bấm **Bắt đầu OCR**. Văn bản hiện bên cạnh ảnh trang để đối chiếu.
3. Bấm **Tải file Word (.docx)**. File cũng được lưu sẵn trong `outputs\`, tên file có kèm tên model (`..._vintern_...` / `..._tesseract_...`) để dễ so sánh.

Tuỳ chọn chung: **Trang PDF** (ví dụ `1-3,5`, để trống = tất cả) và **Ngắt trang Word giữa các trang**.

### Tuỳ chọn của Vintern

| Tuỳ chọn | Ý nghĩa |
|---|---|
| Chế độ nhận dạng | *Nhanh* = greedy. *Kỹ hơn* = beam search 3 (chậm hơn 2–3 lần). |
| Độ chi tiết ảnh | Số ô 448×448 px tối đa. Model tự chọn lưới ô theo tỉ lệ khung hình: trang A4 dọc luôn là 2×3 ô khi chọn từ 6 ô trở lên, nên mức cao hơn chỉ có tác dụng với ảnh dài hoặc ngang. |
| Nâng cao | Sửa prompt, số token tối đa mỗi trang, hệ số phạt lặp từ. |

Tốc độ tham khảo trên Core i5-12400F (6 nhân): ~8 token/giây + ~25 giây đọc ảnh.

Model rất nhạy với câu lệnh. Prompt mặc định yêu cầu **chép nguyên văn**. Nếu thêm các từ như
"trích xuất thông tin chính" hay "trả về dạng markdown", model có xu hướng **tóm tắt / sắp xếp lại** nội dung thay vì chép đúng từng dòng.

### Tuỳ chọn của Tesseract

| Tuỳ chọn | Ý nghĩa |
|---|---|
| Bố cục trang | Chế độ `--psm`: Tự động (3), Một cột (4), Một khối văn bản (6), Chữ rải rác (11). |
| Nối các dòng bị ngắt trong cùng đoạn | Bật: dòng bị xuống hàng do hết lề được nối lại thành đoạn cho dễ sửa trong Word. Tắt: giữ nguyên từng dòng như trên trang. |

- Trang PDF scan (cả trang là một ảnh) được render đúng độ phân giải gốc của ảnh; phóng to hay thu nhỏ làm nhoè dấu tiếng Việt và giảm độ chính xác. PDF chữ vector render ở 300 dpi.
- Văn bản hai cột đặt cạnh nhau (ví dụ quốc hiệu bên phải, tên cơ quan bên trái) thường bị Tesseract đọc ngang thành một dòng.

## Đo chất lượng

Thư mục `benchmark/` chứa bộ 14 ảnh thử có đáp án và script chấm tỉ lệ lỗi ký tự (CER), lỗi từ (WER) cho cả hai model.
Kết quả lần đo gần nhất: [benchmark/KET_QUA.md](benchmark/KET_QUA.md).

```
.venv\Scripts\python.exe benchmark\run_benchmark.py
```

Muốn đo trên tài liệu của bạn: bỏ cặp `ten.png` + `ten.txt` (đáp án gõ tay) vào `benchmark\data\` rồi chạy lại lệnh trên.

## Xuất Excel

Nút **Tải file Excel (.xlsx)** (bản .NET: nút **Excel**, hoặc chọn «Excel» ở ô «File lưu»; dòng lệnh `--excel <file>`):

- Cả văn bản nằm trên một trang tính, đúng thứ tự và vị trí như trang giấy: khối tiêu đề hai cột, đoạn văn, bảng, nơi nhận và
  chữ ký. Phông, cỡ chữ, căn lề theo kiểu văn bản đang chọn, vì file Excel dựng từ chính bản **Word căn chỉnh**.
- Trong bảng kẻ khung, số tiền `17.350.000`, số lẻ `8,5`, phần trăm, ngày `19/12/2026` thành giá trị thật để tính. Chỗ có thể
  hiểu hai cách (`1,234`), số mục `1.1`, mã số, số tài khoản, số bắt đầu bằng 0 giữ nguyên là chữ.
- Các bảng dùng chung cột của trang tính nên có ô gộp. Chữ xanh: đã tự sửa, chữ cam: cần xem lại; trong bảng thì tô nền xanh, vàng.
- In ra vừa khổ giấy theo chiều ngang, sang trang ở chỗ bắt đầu văn bản mới hoặc phụ lục.

Bản OCR không có vị trí chữ (Vintern) thì theo bản Word thường. Mã: `xlsx_export.py` và `dotnet/OcrCore/XlsxExport.cs`,
hai bản ghi ra cùng một nội dung (kiểm tra bằng `kiem_tra_dong_bo.py`).

## Word căn chỉnh theo thể thức văn bản

Với Tesseract, cạnh nút **Tải file Word (.docx)** có nút **Word căn chỉnh** và ô chọn **kiểu văn bản**: cùng nội dung,
nhưng trình bày theo thể thức. Có 7 quy chuẩn sẵn (`kieu_van_ban/kieu_co_san.json`), dùng chung với add-in Word «HNA Văn bản»:

| Kiểu | Khác Nghị định 30 ở chỗ |
|---|---|
| **Văn bản Agribank** (mặc định) – Quy định 979/QyĐ-NHNo-PC ngày 25/4/2023 | Quốc hiệu 12 đi với Tiêu ngữ 13 và ngày tháng 13 (hoặc 13 – 14 – 14, thẻ 1 báo khi lệch cặp); số, ký hiệu 13; tên đơn vị cỡ 12: hai dòng tên Agribank chữ đứng, chi nhánh đậm; phòng giao dịch thì dòng chi nhánh để chữ đứng, tên phòng đậm; chi nhánh viết liền sau «VIỆT NAM» được đưa xuống dòng riêng; lề phải 20 mm, thụt đầu dòng 1,27 cm |
| Hành chính – Nghị định 30/2020/NĐ-CP | (mô tả bên dưới) |
| Văn bản của Đảng – HD 05-HD/VPTW | «ĐẢNG CỘNG SẢN VIỆT NAM» cỡ 15 gạch chân; dấu «*» dưới tên cơ quan; tên loại cỡ 15, «-----» dưới trích yếu; giãn dòng chính xác 20 pt; căn cứ chữ đứng; «Nơi nhận:» cỡ 14 gạch chân; chức vụ người ký không đậm |
| Văn bản của Đoàn – HD 29-HD/TWĐTN | «ĐOÀN TNCS HỒ CHÍ MINH» cỡ 15 gạch chân; «***» dưới tên cơ quan; tên loại cỡ 16, đường kẻ dưới trích yếu; lề phải 20 mm, thụt đầu dòng 12,7 mm |
| Công đoàn – QĐ 933/QĐ-TLĐ | căn cứ chữ đứng |
| Công an nhân dân – TT 26/2019/TT-BCA | như Nghị định 30 |
| Quân đội – TT 68/2023/TT-BQP | căn cứ chữ đứng, số / ngày tháng cỡ 13 |

**Tự nhận biết** (mặc định): mỗi văn bản trong file được chọn kiểu theo phần đầu của nó (quốc hiệu/tiêu đề, tên cơ quan,
số) – «ĐẢNG CỘNG SẢN VIỆT NAM» → Đảng, «ĐOÀN TNCS HỒ CHÍ MINH» → Đoàn, «CÔNG ĐOÀN …» → Công đoàn, «BỘ CÔNG AN»,
«CÔNG AN TỈNH …» → Công an, «BỘ QUỐC PHÒNG», «QUÂN KHU …» → Quân đội; không khớp thì dùng kiểu dự phòng (mặc định
Agribank). Nhiều kiểu cùng khớp thì cụm từ khoá dài hơn (cụ thể hơn) thắng. Thử trên 22 văn bản thật: 7 văn bản
Công đoàn Agribank, 1 văn bản Đảng ủy, 1 văn bản Đoàn thanh niên nhận đúng kiểu, các văn bản hành chính còn lại ra Nghị định 30.

**Cài đặt mẫu thể thức** (bấm «⚙ Cài đặt thể thức…»; bản .NET: nút «Cài đặt thể thức»): màn hình giống hệt ở bản Python, bản
.NET và add-in Word. Sửa thẳng quy chuẩn có sẵn (bấm «Khôi phục thông số chuẩn» để quay lại), hoặc «Nhân bản» / «Thêm quy chuẩn»
để làm quy chuẩn riêng; điền từ khoá nhận biết (vd `AGRIBANK, NGAN HANG NONG NGHIEP`) ở thẻ 10. Thẻ 1 báo các thông số ngoài quy
định và có nút đưa về đúng giới hạn.

Phần người dùng sửa nằm ở **một tệp chung** `%APPDATA%\HnaVB\kieu_van_ban\kieu_tu_tao.json`: sửa ở bản nào thì hai bản kia dùng
ngay, kể cả khi Word đang mở. Kiểu tự tạo của phiên bản trước (`kieu_van_ban/kieu_tu_tao.json` trong thư mục app) được chuyển
sang một lần. Theo cấu hình, bước này cũng ghi lại đúng chữ quốc hiệu, tiêu ngữ khi OCR đọc sai vài chữ, viết hoa tên cơ quan, ngắt
dòng tên cơ quan cấp trên như đã đặt (ô «mỗi dòng ngăn bằng dấu |») và
thống nhất dấu đầu dòng, dấu cuối dòng ở danh sách nơi nhận; nội dung khác giữ nguyên.

### Ba bản phải đi cùng nhau

OCR Python, OCR .NET (`dotnet/`) và add-in Word dùng chung định nghĩa, cấu hình và cách dựng Word. **Sửa ở một bản thì sửa cả
ba**, rồi chạy:

```
.venv\Scripts\python.exe kiem_tra_dong_bo.py
```

Lệnh này dựng cùng một văn bản với gần 150 bộ thông số bằng Python và C# rồi so từng đoạn; kiểm tra thông số nào cũng có tác dụng,
luật hợp chuẩn của web và .NET như nhau, add-in giữ đủ mọi thông số. Hai bộ đóng gói tự chạy nó và dừng nếu lệch.

| Muốn sửa | Sửa ở |
|---|---|
| Thêm / đổi thông số, nhãn, bố cục màn hình, giá trị chuẩn, giới hạn hợp chuẩn | `kieu_van_ban/kieu_co_san.json` (cả ba màn hình tự đổi theo) |
| Cách thông số ảnh hưởng tới tệp Word | `nd30_docx.py` và `dotnet/OcrCore/Nd30.cs`; với add-in: `KieuBridge.cs` và engine Word |
| Đọc / ghi cấu hình | `kieu_van_ban.py` và `dotnet/OcrCore/KieuVanBan.cs` (add-in biên dịch cùng tệp này) |
| Màn hình cài đặt | `static/kieu.js`, `static/kieu.css` và `dotnet/KieuUI/` (app OCR .NET và add-in dùng chung) |
| Luật hợp chuẩn | `static/kieu.js` và `dotnet/OcrCore/HopChuan.cs` |

Kiểu Nghị định 30:

- A4, lề trên/dưới 20 mm, trái 30 mm, phải 15 mm; Times New Roman; nội dung cỡ 14, căn đều, thụt đầu dòng 10 mm,
  cách đoạn 6 pt, giãn dòng 1,15; số trang giữa đầu trang, bỏ ở trang đầu, mỗi văn bản đánh lại từ 1.
- **Khối tiêu đề** dựng lại thành bảng không viền: tên cơ quan (cơ quan cấp trên không đậm, cơ quan ban hành
  in đậm, đường kẻ ngắn bên dưới) | quốc hiệu đậm, tiêu ngữ đậm gạch chân; số/ký hiệu, trích yếu «V/v» | địa danh,
  ngày tháng in nghiêng. Chữ trên dấu «CÔNG VĂN ĐẾN» và ghi chú tay phía trên được tách ra một dòng chữ nhỏ ở đầu trang.
- Tên loại văn bản và trích yếu in đậm giữa trang, đường kẻ ngắn bên dưới; thẩm quyền ban hành của quyết định
  (vd «BAN THƯỜNG VỤ …») đậm giữa trang; «Kính gửi» giữa trang; căn cứ, «Xét đề nghị» in nghiêng; Chương, Mục giữa
  trang đậm; Điều, mục La Mã in đậm.
- **Khối chữ ký** thành bảng không viền: «Nơi nhận:» (12, đậm nghiêng) và các dòng nơi nhận (11) | quyền hạn, chức vụ
  (đậm), khoảng trống để ký, họ tên (đậm); không bị tách sang hai trang. Văn bản nhiều trang được nối liền (đoạn bị ngắt giữa
  hai trang nối lại, bỏ số trang cũ); phụ lục sau chữ ký sang trang mới.

**Chỉ định dạng, không sửa chữ.** Khối tiêu đề và khối chữ ký được tách cột theo VỊ TRÍ chữ trên trang mà Tesseract trả
về (văn bản OCR đã nối dòng thì hai cột trộn vào nhau), nên chữ trong hai khối này lấy từ lần đọc OCR, chưa qua sửa
chính tả. Bảng kẻ khung ra thành bảng Word (xem mục dưới).

## Bảng kẻ khung

Tuỳ chọn **Dựng lại bảng kẻ khung thành bảng Word** (Tesseract, bật sẵn; `bang_bieu.py`, bản .NET `BangBieu.cs`):

1. Tìm đường kẻ ngang / dọc trên ảnh (cho phép kẻ in mờ, đứt nét; nối đoạn kẻ hở, kéo đầu kẻ chạm kẻ vuông góc).
   Kẻ mảnh in xám / quét nhạt (thường gặp ở phụ lục) được tìm thêm ở ngưỡng sáng hơn, nhưng chỉ nhận nét mảnh, gần
   liền, đủ dài hoặc nối liền kẻ đã có – để nét chữ đậm («STT», dòng tiêu đề in đậm) không thành đường kẻ. Kẻ dọc
   chỉ được nối qua chỗ hở còn vết mực (không nối xuyên dòng chữ giữa hai bảng con thẳng cột).
2. Vùng trắng được kẻ bao kín là một ô – ô gộp cột, gộp hàng ra đúng. Đường biên hàng / cột gom từ mép các ô.
   Bảng con nằm trong ô «Nội dung» (bảng mức giảm lãi suất, bảng mã sản phẩm) được ghép vào bảng ngoài: cột bảng con
   thành cột gộp, đoạn chữ trên / giữa / dưới bảng con là ô gộp ngang; khe hẹp giữa bảng con và kẻ ô ngoài bị bỏ.
   Ô ngoài được đánh dấu bằng hai dấu `▣` ở hai đầu hàng đầu của nó. Bảng con nhận ra nhờ khung riêng: hai kẻ dọc cùng đầu
   cùng cuối, cách kẻ ô ngoài một khe không có kẻ ngang đi qua. File Word dựng lại thành bảng thật nằm trong ô, có khe hở quanh
   viền như trên giấy; Excel không có bảng trong ô nên giữ lưới chung. Bảng kéo sang trang sau nối theo khung bảng ngoài.
3. Tesseract đọc cả trang như khi không dựng bảng (chữ không đổi), rồi từng từ được xếp vào ô theo vị trí. Chữ rác do
   kẻ sinh ra («|», «1», «]» nằm trên đường kẻ) bị bỏ; ô trống (số thứ tự đứng một mình hay bị bỏ) được đọc lại riêng.
4. Ô gộp nhiều hàng nhưng chữ là hai khối rời (kẻ hàng in mất) được tách lại theo hàng.
5. Bảng ghi vào văn bản dạng markdown `| ô | ô |`: dòng `|---|------|` mang độ rộng cột, `<<` / `^^` là ô gộp vào ô
   bên trái / phía trên. Word thường và Word căn chỉnh dựng lại bảng thật (độ rộng cột theo ảnh, mỗi cột ít nhất
   10 mm, chữ cỡ 12; hàng đầu in đậm khi là hàng tiêu đề), có thể sửa tay trong ô kết quả trước khi lưu.

Bỏ qua (vẫn ra dòng chữ như trước): bảng không kẻ khung, khung một cột (dấu «CÔNG VĂN ĐẾN»), khung nhỏ dưới 2,5 inch,
lưới phần lớn không khép kín, và bảng thiếu kẻ hàng (một ô có từ 3 dòng chỉ toàn số – nhiều bản ghi dồn vào một ô).

Thử ngày 18/12/2026: trên 29 trang có đáp án, số từ sai giữ nguyên (39 / 140 / 92) khi bật hay tắt; 4 trang có bảng
ra bảng đúng cấu trúc (danh sách khen thưởng có ô gộp, lịch đoàn công tác kẻ hàng mờ, bảng mẫu). Trên khoảng 30 trang
có bảng của PDF Agribank (phụ lục mẫu biểu, sổ theo dõi 19 cột tiêu đề hai tầng, danh sách chi nhánh chữ nhỏ) bảng
nhận ra đúng khung; tiêu đề nhiều tầng chữ nhỏ thì chữ trong ô còn sai như khi đọc thường. Bản .NET cho đúng cùng
bảng, cùng chữ trong ô với bản Python (so trên 16 trang).

Bổ sung cùng ngày – văn bản 64 trang có phụ lục kẻ mảnh in xám, bảng con trong ô «Nội dung»: trước chỉ nhận bảng ở
15 trang, nay 58 trang (đủ các trang có bảng), bảng con ra thành cột gộp, chữ giữa hai bảng con thành một ô. Trên
257 trang PDF thử, các trang khác với trước đều tốt hơn (không còn tách ô ở nét chữ «STT» / chữ gạch ngang, nhận
thêm cột kẻ mờ, ô trống thấp không bị gộp mất); 29 trang có đáp án vẫn 39 / 140 / 92. Ảnh trang của bản .NET (PDFium)
và bản Python (PyMuPDF) lệch nhau dưới một điểm ảnh – bộ tìm bảng cho cùng kết quả trên cả hai (khác 3-4 ô / 64 trang).

Thử ngày 17/12/2026 trên 24 văn bản (20 văn bản công đoàn, hành chính 150 dpi và 4 văn bản Agribank 300 dpi), chuyển
sang PDF bằng Word rồi so bằng mắt với bản gốc: khối tiêu đề đặt đúng cột ở cả 24 (vài văn bản còn ký tự rác do chữ
viết tay, con dấu đè chữ); khối chữ ký nhận ra ở cả 24, nhưng 5 văn bản thiếu cột người ký và 2 văn bản thiếu họ tên
vì Tesseract không đọc được chữ bị chữ ký, con dấu đè; 2 văn bản lẫn chữ trong con dấu vào dòng chức vụ.

## Sửa chính tả sau OCR (thử nghiệm)

Tuỳ chọn **Sửa chính tả bằng AI (ChinhtaAI)** trong phần Tesseract chạy thêm một bước sau OCR: bộ soát chính tả
ChinhtaAI (lấy từ add-in Word VBTM: mô hình ProtonX v1.4 chạy CTranslate2 trên CPU + từ điển, luật) đọc văn bản
và đề xuất chỗ sửa. App chỉ **tự sửa** lỗi chắc chắn (tô **xanh lá**), còn chỗ nghi ngờ chỉ **tô vàng** để bạn xem lại;
cả hai màu có trong ô văn bản (rê chuột xem chữ OCR gốc / gợi ý) và trong file Word.

Không tự sửa (chỉ tô vàng): lỗi ChinhtaAI xếp loại nghi ngờ, lặp từ, từ có chữ số, từ IN HOA ngắn (tên riêng, viết tắt),
**tên riêng** (từ Viết Hoa đứng cạnh từ Viết Hoa khác – mô hình hay đổi tên người, vd `Thy→Thủy`),
và một từ đơn có trong từ điển bị đổi sang từ khác (mô hình hay đổi nhầm `gói→gối`, `rao→rào` ở văn miêu tả).
Bỏ qua hẳn: đổi kiểu đặt dấu thanh (`hoà/hòa`), câu không có chữ tiếng Việt, từ không dấu không có dạng âm tiết tiếng Việt
(tiếng Anh xen trong biểu mẫu như `Banking`, `date`; ký tự rác như `kx`), chữ cái đánh mục (`d)`, `g)`) và chữ viết tắt
in hoa bị đổi sang chữ viết tắt khác (`HĐTV→HSNV`), từ đơn không dấu 1–2 chữ cái (`At`, `to`),
chữ viết tắt dài (`CĐCSTV`), địa chỉ web. `Vív` (OCR đọc nhầm `V/v`) được sửa thẳng thành `V/v`. Ký hiệu lẫn hoa/thường (`NHNo`, `QyĐ`) được che trước khi gửi sang
ChinhtaAI vì bản ChinhtaAI của VBTM 2.4.1 báo lỗi cả dòng khi gặp chúng; dòng nào ChinhtaAI vẫn lỗi thì giữ nguyên OCR.

**Cài**: chép thư mục `ChinhtaAI` (có `worker.py`, `python_embed\`, `model_ct2\`, khoảng 380 MB) vào `tools\ChinhtaAI`,
hoặc đặt biến môi trường `CHINHTA_DIR` trỏ tới thư mục đó. ChinhtaAI chạy ở tiến trình riêng bằng Python của chính nó
(qua `chinhta_worker.py`), nên không cần cài thêm gói nào vào `.venv` và không sửa file nào của ChinhtaAI.
Lần đầu bật mất khoảng 30–60 giây để nạp mô hình, sau đó dưới 1 giây mỗi trang A4.

`chinhta_worker.py` chạy `worker.py` gốc kèm hai bản vá lúc chạy: (1) hàm tìm từ gần nhất trong từ điển ~79.000 từ của
ChinhtaAI tính Levenshtein bằng Python với mọi từ, 5–7 giây mỗi từ lạ, chiếm ~95% thời gian (mô hình AI chưa tới 1 giây/trang) –
thay bằng bản numpy cho cùng kết quả, nhanh ~37 lần; (2) bổ sung hàm `SyllableParser.is_valid_vietnamese_syllable` mà bản
VBTM 2.4.1 gọi nhưng thiếu. `spell_correct.py` gửi cả trang trong một lần gọi để mô hình chạy theo lô, và cố định
`PYTHONHASHSEED` vì ChinhtaAI duyệt từ điển kiểu set nên gợi ý cho từ lạ có thể đổi giữa các lần chạy.
Thử nhanh: `.venv\Scripts\python.exe spell_correct.py "kết quả cống tác năm 2026"`.

**Đo**: `run_benchmark.py --engines tesseract_ct tesseract_ft_ct` chấm thêm hai cột «+ sửa chính tả AI», dùng lại văn bản
Tesseract đã lưu trong `benchmark/results/` (cùng đầu ra OCR, chỉ khác bước sửa). Lần đo 17/12/2026 trên 14 ảnh:

| | CER | WER |
|---|---:|---:|
| Tesseract `vie` | 0,7% | 3,1% |
| Tesseract `vie` + sửa chính tả | 0,4% | 1,7% |
| Tesseract `vie_agri` | 0,4% | 1,2% |
| Tesseract `vie_agri` + sửa chính tả | 0,4% | 1,0% |

Không ảnh nào bị tăng WER; riêng `13_anh_chup_nghieng` với `vie_agri` tăng CER 2,2% → 2,5% vì một chỗ sửa sai
(`thoắn→trớn`, đúng là `thoăn`). Danh sách từng chỗ đã sửa / đánh dấu ở cuối [benchmark/KET_QUA.md](benchmark/KET_QUA.md).

Ảnh benchmark phần lớn là văn miêu tả, nơi mô hình (học trên văn hành chính) đoán kém. Thử trên 4 văn bản scan thật của
Agribank (122 trang, ~50.000 từ, OCR bằng `vie_agri`, không có đáp án nên kiểm bằng mắt từng chỗ trên ảnh trang, 16/12/2026):
ChinhtaAI (có từ điển nghiệp vụ, xem dưới) tự sửa 174 chỗ:

| | Số chỗ |
|---|---:|
| Đúng (vd `hoạt đồng→hoạt động`, `thống tin→thông tin`, `dẫn sự→dân sự`, `lõi suất→lãi suất`) | 155 |
| Chữ OCR vốn sai, sửa vẫn sai (chủ yếu ở bảng, công thức, mẫu biểu) | 17 |
| OCR đọc đúng nhưng **bản in gốc** có lỗi đánh máy, bị sửa theo (`Sổ tiền→Số tiền`, `cợ quan→cơ quan`) | 2 |

Tô vàng 95 chỗ. Sửa cả 122 trang mất khoảng 75 giây. Cần bản chép **nguyên văn** (kể cả lỗi của bản gốc) thì xem lại các
chỗ tô xanh hoặc tắt tuỳ chọn này.

**Từ điển nghiệp vụ** – [dictionaries/agribank.txt](dictionaries/agribank.txt), mỗi dòng một từ/cụm từ, `#` là chú thích.
Các mục này được nạp vào ChinhtaAI như từ đúng, và chữ OCR đã viết đúng một mục thì không bị đổi hay tô vàng
(trước đó `Rút lãi` bị đổi thành `Rút lại`). Thêm từ: sửa file đó hoặc thêm file `.txt` khác vào `dictionaries/`, rồi mở lại app.
Bản đầu của từ điển lập từ chính 122 trang trên, nên số liệu đó không cho biết hiệu quả trên văn bản mới.

**Thử trên văn bản mới** (17/12/2026): 20 văn bản công đoàn, hành chính của một chi nhánh, 71 trang, ~23.000 từ, phần lớn quét
150 dpi, có dấu chìm chéo trang và nhiều danh sách tên người. Cột giữa là kết quả khi **chưa** chỉnh gì theo bộ này – con số
nên dùng để dự đoán cho văn bản lạ; cột phải là sau khi thêm luật tên riêng, chữ viết tắt dài, địa chỉ web, `V/v` và bổ sung
từ điển theo chính các lỗi vừa thấy:

| | Trước khi chỉnh | Sau khi chỉnh |
|---|---:|---:|
| Tự sửa | 156 | 118 |
| – đúng | 110 (71%) | 99 (84%) |
| – làm hỏng chữ OCR đọc đúng (vd `HỘI SỞ→CƠ SỞ`, `Lâu dài→Lâu đài`) | 26 | 3 |
| – chữ OCR vốn sai, sửa vẫn sai | 11 | 7 |
| – đúng chữ, sai hoa/thường | 4 | 4 |
| – sửa theo lỗi của bản gốc | 5 | 5 |
| Tô vàng | 154 | 163 |

Trước khi chỉnh, từ điển không làm thay đổi kết quả nào trên bộ này (có hay không có đều như nhau). Đối chiếu toàn văn 6 trang
chọn ngẫu nhiên (đếm bằng mắt, gần đúng): khoảng 40 từ OCR sai, bước này tự sửa được 4, tô vàng thêm khoảng 14, còn lại hơn một
nửa không được phát hiện – vẫn phải soát lại bằng mắt, nhất là bảng, tên người và số. Trên 122 trang cũ các luật mới không đổi chỗ
tự sửa nào (174), tô vàng 95 → 93; benchmark 14 ảnh không đổi.

**Bản quét thô (dưới 200 dpi)** – hai việc app tự làm, không cần ChinhtaAI (đo ngày 17/12/2026):

1. **Model riêng `vie_agri150`** (`vie_agri` học thêm, xem [finetune/README.md](finetune/README.md), mục *Bản quét thô*): trang PDF quét
   dưới 200 dpi, hoặc ảnh tải lên có độ phân giải ước lượng dưới 200 dpi, tự đọc bằng model này khi đang chọn `vie_agri`.
   Ở 150 dpi đen trắng, `vie_agri` hay đọc thừa dấu thanh trên chữ có dấu mũ (`Trâm→Trầm`, `Quyên→Quyền`, `quân→quần`,
   `tôi→tối`, `Rông→Rồng`); trên 400 dòng vẽ để thử, lỗi loại này giảm từ 88 xuống 17 trên 830 chữ, chữ có dấu thanh không bị
   đọc sai thêm (4 → 2 trên 775). Trang quét nét vẫn dùng `vie_agri`: ở đó model mới hay bỏ mất dấu thanh (`Đồng→Đông`).
2. **Đọc kỹ** (ô *Đọc kỹ*, mặc định *Tự động*): sau lần đọc đầu, trang nào Tesseract báo độ tin cậy trung bình dưới 92% thì đọc thêm
   bốn lần – bản đã xoá kẻ dọc, bản làm mờ nhẹ, bản phóng 1,5 lần, bản làm mờ rồi phóng 2 lần – rồi bỏ phiếu từng từ
   (`tesseract_engine.ocr_careful`); chỗ các lần đọc không khớp nhau được tô vàng. *Luôn đọc kỹ mọi trang* hoặc *Tắt* chọn ở cùng ô.

Số từ sai hoặc thiếu, so với đáp án chép tay (không tính con dấu, chữ viết tay). Cách làm và ngưỡng 92% được chọn trên ảnh
benchmark và 8 trang đầu; 7 trang kiểm chứng (6 trang 150 dpi đen trắng, 1 trang 300 dpi) chỉ dùng để đo:

| | 14 ảnh benchmark (2.247 từ) | 8 trang để chọn (2.597 từ) | 7 trang kiểm chứng (2.715 từ) |
|---|---:|---:|---:|
| Trước đây: `vie_agri`, đọc một lần | 48 | 170 | 104 |
| Bây giờ: chọn model + tự đọc kỹ | 39 | 140 | 92 |

Chỉ tính trang 150 dpi, kèm sửa chính tả: 8 trang để chọn 144 → 117, 6 trang kiểm chứng 75 → 66 – ngang với cách đọc kỹ mọi
trang thử trước đó (119 và 67), nhưng chỉ trang kém tự tin mới phải đọc lại. Thời gian: trang không cần đọc kỹ như cũ (~2 giây),
trang cần đọc kỹ khoảng gấp đôi. Đọc kỹ chỉ còn lợi chút ít sau khi đổi model (ảnh benchmark còn kém đi nếu đọc kỹ mọi ảnh).
Trên 16 trang quét 150 dpi *xám* (không phải đen trắng) của bộ 122 trang cũ – loại ảnh model mới chưa được đo – hai model đọc khác
nhau 191 chỗ trên 3.912 từ, phần lớn ở dấu chấm dẫn dòng, ô vuông; trong các chỗ phân định được bằng mắt, model mới đúng 14 chỗ,
model cũ đúng 16 chỗ. Bộ đo còn nhỏ; chưa có trang nào bị dấu chìm đè nặng.

**Lưu ý giấy phép**: mô hình ProtonX v1.4 dùng giấy phép *ProtonX Text Correction Model License (v1.4-NC)* – không dùng
cho mục đích thương mại; mã ChinhtaAI thuộc tác giả VBTM. Kho này **không chứa** ChinhtaAI (`tools/ChinhtaAI/` nằm trong
`.gitignore`), chỉ gọi nó nếu máy có sẵn. Kiểm tra điều khoản trước khi dùng thật hoặc đóng gói kèm bộ cài.

## Fine-tune Tesseract

Thư mục `finetune/` có sẵn môi trường để huấn luyện tiếp model `vie` trên dữ liệu của bạn (chạy bằng CPU): nhập dataset có sẵn, hoặc sinh / cắt ảnh dòng chữ, rồi huấn luyện, đo và xuất model. Model xuất ra tự hiện trong app ở ô **Dữ liệu huấn luyện** khi chọn Tesseract.

Cách dễ nhất là dùng trang web: bấm **Huấn luyện Tesseract →** ở góc trên trang OCR (hoặc mở <http://127.0.0.1:8686/finetune>). Trang này nhập / sửa dữ liệu, huấn luyện, đo, xuất model bằng nút bấm. Hướng dẫn: [finetune/README.md](finetune/README.md).

```
.venv\Scripts\python.exe finetune\ft.py check
```

## Bản .NET Framework (tuỳ chọn, không cần Python)

Ngoài bản Python (`dist\OCR-TiengViet.zip`, đủ tính năng), có bản C# cho .NET Framework 4.7.2 trở lên:
`dist\OCR-TiengViet-NET.zip` (76 MB, giải nén 122 MB, không kèm và không gọi Python). Người dùng tải **một trong hai**. Bản .NET là
**ứng dụng cửa sổ Windows** (WinForms): bấm đúp exe, kéo thả PDF / ảnh, bấm Bắt đầu, xem ảnh trang cạnh chữ (tô xanh /
vàng, sửa tay được), rồi lưu Word. Giao diện web như bản Python vẫn có qua `OCR-TiengViet.exe --web` (cổng 8687, chạy
song song được với bản Python ở 8686).

| | Bản Python | Bản .NET |
|---|---|---|
| Tesseract, tự chọn `vie_agri`/`vie_agri150`, tự đọc kỹ | có | có (cùng luật, cùng ngưỡng) |
| Sửa chính tả | ChinhtaAI của VBTM (chép thư mục vào `tools\ChinhtaAI`) | mô hình ProtonX chạy trong app (ONNX Runtime), kèm sẵn |
| Từ điển nghiệp vụ `dictionaries\` | có | có |
| Từ điển tiếng Việt của VBTM (79.000 từ) + từ đúng / từ sai của người dùng, quản lý trên giao diện | dùng qua ChinhtaAI | có (`dotnet\tu_dien\`) |
| Word thường, Word căn chỉnh theo kiểu văn bản (NĐ 30, Đảng, Đoàn, … tự tạo) | có | có |
| Vintern, trang huấn luyện Tesseract | có | không |
| Đọc PDF | PyMuPDF | PDFium (`dotnet\native\pdfium.dll`, bản chromium/8206 của bblanchon/pdfium-binaries) |
| Ảnh WEBP | có | không (PDF, PNG, JPG, BMP, TIFF) |
| Cần | Python đóng kèm | Windows 10 (1803+) / 11 64-bit: có sẵn .NET Framework 4.7.2+; thư viện Visual C++ 2022 kèm trong gói |

Mã nguồn: `dotnet\OcrCore` (thư viện; ứng dụng C# .NET 4.7.2 khác tham chiếu được `OcrCore.dll`) và `dotnet\OcrApp`
(máy chủ web + dòng lệnh `OCR-TiengViet.exe --ocr file.pdf --chinh-ta --nd30 ket_qua.docx`). Dựng gói:
`.venv\Scripts\python.exe installer\build_dotnet.py` (cần .NET SDK, Visual Studio 2022 / Build Tools để lấy thư viện
Visual C++ được phép phân phối kèm, và mô hình `models\protonx`; biên dịch, gom file, chạy thử dòng lệnh và giao diện
web – có sửa chính tả – rồi mới nén).

### Dung lượng gói .NET

Gói ban đầu 148 MB (giải nén 282 MB); hiện 76 MB (122 MB), không tách gói, chất lượng không giảm:

- `libtesseract-5.dll` của bản Tesseract cài trên máy kèm ~95 MB thông tin gỡ lỗi (DWARF): `strip_pe_debug` trong
  `installer\build_installer.py` bỏ đi khi đóng gói (cả gói Python). OCR ra giống hệt từng byte.
- Ba bộ `.traineddata` được chuyển sang dạng số nguyên khi đóng gói (`lstmtraining --convert_to_int`, như bộ "fast"):
  1,7 MB thay vì 12,4 MB mỗi bộ. Trên 29 trang có đáp án: số từ sai 37 / 155 / 88 (số thực: 39 / 155 / 91), nhanh hơn
  ~25%. Bản số thực vẫn giữ trong kho để huấn luyện tiếp.
- ProtonX: bảng nhúng của encoder và decoder giống hệt nhau, lưu một lần (`embed_tokens.bin`); các lớp MatMul nén 4-bit,
  lớp ra và bảng nhúng 8-bit: 66 MB thay vì 101 MB, sửa chính tả chậm hơn ~50% (khoảng 1 giây / trang).
- Nén 7-Zip / LZMA thay zip chỉ bớt thêm ~10%, nên vẫn dùng zip.

### Sửa chính tả ProtonX trong bản .NET

- Mô hình: [protonx-models/protonx-tc-v1.4](https://huggingface.co/protonx-models/protonx-tc-v1.4) (T5, 62,5 triệu
  tham số), **giấy phép ProtonX v1.4-NC: chỉ dùng phi thương mại** (`models\protonx\LICENSE.md`). Chuyển sang ONNX nén 4/8-bit
  (~66 MB) bằng `installer\protonx_onnx.py`; `models\protonx\` không đưa lên kho (dựng lại bằng kịch bản này).
- Viết lại bằng C#: bộ tách từ (`T5Tokenizer.cs`, cùng bảng chuẩn hoá SentencePiece), giải mã tham lam
  (`T5Onnx.cs`), các luật sau mô hình của ProtonX – giữ tên riêng / số, cụm cố định, ngày tháng bằng chữ
  (`ProtonxRules.cs`, chép từ `phrase_rules.py`, mã MIT). Bản float32 cho kết quả **giống hệt** pipeline Python của
  ProtonX trên 353 dòng thử (từng token, từng câu); bản đóng gói nén 4/8-bit (xem trên).
- Dòng dài được chia thành đoạn ≤ 40 từ (mô hình chỉ viết ra tối đa 128 token). So bản OCR với câu mô hình viết lại:
  khác dấu → tự sửa (trong tên riêng thì tô vàng); khác chữ → tự sửa khi từ OCR không phải âm tiết tiếng Việt và lệch
  1–2 chữ (`Đ1ều` → `Điều`, `llội` → `Hội`), còn lại tô vàng; thêm/bớt từ, số (kể cả `12` → `13`, `2a` → `la`), chữ viết tắt, tiếng nước ngoài, thuật ngữ
  trong từ điển nghiệp vụ: không đụng tới.
- Từ điển (như VBTM, thư mục `tu_dien\`): `tudien.txt` (từ điển chính của VBTM, ~79.000 từ), `tudung.txt` (từ đúng:
  không bao giờ sửa / tô vàng), `tusai.txt` (từ sai: luôn tô vàng; viết `từ sai => từ đúng` thì tự sửa). Từ điển dùng để:
  không đổi một từ đúng thành từ không có trong từ điển; tự sửa khi từ mới ghép với từ bên cạnh thành từ có trong từ điển
  (`thi xã` → `thị xã`, `Chính phù` → `Chính phủ`); khi cả từ OCR lẫn từ mới đều đúng mà không từ ghép nào phân xử
  (`gói` / `gối`, `rao` / `rào`) thì chỉ tô vàng; gợi ý từ gần nhất (tô vàng) cho từ không có trong từ điển mà mô hình
  để nguyên. Quản lý trên giao diện: «📖 Quản lý từ điển» (dưới ô sửa chính tả), hoặc bấm vào chữ tô xanh / vàng trong
  kết quả để thêm từ OCR gốc vào «Từ đúng».
- Kết quả (17/12/2026, 29 trang có đáp án, số từ sai – càng ít càng tốt):

| | 14 ảnh mẫu | 8 trang Agribank (dùng để chọn luật) | 7 trang Agribank (kiểm chứng) |
|---|---|---|---|
| OCR (bản .NET) | 39 | 155 | 91 |
| + ChinhtaAI (bản Python) | 31 | 146 | 83 |
| + ProtonX, chưa có từ điển | 30 | 144 | 77 |
| + ProtonX + từ điển VBTM | 25 | 145 | 79 |
| Gói hiện tại (Tesseract số nguyên, ProtonX 4/8-bit), cả quy trình | **23** | 146 | **78** |

  Có từ điển: tổng số từ sai gần như không đổi (249 so với 251) nhưng chỗ tự sửa **sai** giảm từ 5 xuống 1 – các chỗ
  phân vân chuyển sang tô vàng. Tự sửa 52 chỗ: 42 chỗ chắc chắn đúng, 1 chỗ sai (tên riêng «Thy» → «Thụy»), 9 chỗ không
  đối chiếu được với đáp án. Tốc độ khoảng 1 giây mỗi trang, nạp mô hình dưới 1 giây.

So với bản Python ở phần OCR (cùng 15 trang PDF và 14 ảnh có đáp án, không sửa chính tả):

- 14 ảnh: văn bản **giống hệt** từng ký tự (cùng cách xử lý ảnh, cùng tesseract.exe; phần bỏ phiếu đọc kỹ chép đúng
  thuật toán `difflib`).
- 15 trang PDF: 4 trang giống hệt, các trang khác lệch vài từ vì PDFium và PyMuPDF thu nhỏ ảnh quét (thường lớn hơn trang
  1 điểm ảnh) theo cách khác nhau. Tổng số từ sai so với đáp án: Python 232, .NET 246 (7 trang kiểm chứng: 92 và 91;
  8 trang dùng để chọn: 140 và 155). Đã thử lấy thẳng ảnh quét gốc hoặc tắt làm mịn ảnh: không tốt hơn.
- Word NĐ 30 (xem bằng Word): bố cục giống bản Python.

## Đóng gói thành file nén (chạy không cần cài đặt)

**Bấm đúp `tao_bo_cai.bat`** ở thư mục gốc (khoảng 1–2 phút) để tạo `dist\OCR-TiengViet.zip` (khoảng 96 MB). Script này:

1. Xuất lại model fine-tune `vie_agri` nếu checkpoint (`finetune\work\checkpoints\vie_agri_checkpoint`) mới hơn file `models\tessdata_best\vie_agri.traineddata`. Nếu lúc đó đang huấn luyện (`lstmtraining` đang chạy), script hỏi có xuất từ checkpoint giữa chừng không; mặc định dùng bản đã xuất trước đó.
2. Gom app, Python, thư viện, Tesseract và dữ liệu tiếng Việt vào `build\stage`.
3. **Chạy thử** bản đóng gói bằng chính Python và thư viện của nó (`installer\kiem_tra_ban_cai.py`): OCR bằng Tesseract một ảnh PNG, một PDF và một PDF scan 300 dpi, rồi xuất Word; sau đó bấm đúp `OCR-TiengViet.exe` (không đối số) xem app có tự mở không. Lỗi chỗ nào (ví dụ thiếu `numpy`, vốn chỉ có khi đã tải Vintern) thì dừng, **không** tạo file nén.
4. Nén thành `dist\OCR-TiengViet.zip`, rồi mở thư mục `dist`.

Chạy tay: `.venv\Scripts\python.exe installer\build_installer.py --refresh-finetune --test` (bỏ `--refresh-finetune` nếu không muốn xuất lại model, bỏ `--test` để bỏ qua bước chạy thử). Thêm `--setup` nếu muốn dựng thêm bộ cài `dist\OCR-TiengViet-Setup.exe` bằng Inno Setup 6 (xem mục dưới).

### Người dùng làm gì

1. Giải nén `OCR-TiengViet.zip` ra một thư mục (nên gần ổ đĩa, ví dụ `D:\OCR-TiengViet`: Windows giới hạn đường dẫn 260 ký tự). Tải từ trình duyệt thì chuột phải file `.zip` → *Properties* → tick *Unblock* → OK **trước khi** giải nén.
2. Bấm đúp **`OCR-TiengViet.exe`**: app mở trong trình duyệt. Đóng cửa sổ đen là tắt app. Không cần quyền quản trị, không ghi gì vào hệ thống; gỡ bỏ bằng cách xoá thư mục (file Word đã xuất nằm trong `app\outputs`).
3. Tesseract với dữ liệu `vie_agri` dùng được ngay, không cần mạng. Muốn dùng Vintern thì bấm nút **Tải Vintern** trong app (xem dưới).

### Vì sao là file .zip với `OCR-TiengViet.exe`, không phải bộ cài

Máy bật **Smart App Control** chỉ cho chạy file có chữ ký số hợp lệ hoặc có uy tín trên đám mây của Microsoft. Bộ cài Inno Setup và trình gỡ do mình tự dựng không có chữ ký, mỗi lần dựng lại là một file mới nên không bao giờ có uy tín, và bị chặn. Tải `.zip` từ web thì mọi file giải nén ra còn mang dấu «tải từ Internet», khi đó bấm đúp `.bat` hay `.lnk` cũng bị chặn ("Dangerous file extension from the web"). Vì vậy bản `.zip` chỉ chứa các file chạy được dưới Smart App Control, và lối vào là:

- `OCR-TiengViet.exe` – chính là `python.exe` của Python Software Foundation đổi tên (chữ ký số vẫn hợp lệ, đã kiểm tra bằng `Get-AuthenticodeSignature`). Khi bấm đúp không có đối số, `Lib\site-packages\sitecustomize.py` (do script build sinh ra) mở app thay vì cửa sổ Python.
- Không có file `.bat`/`.lnk` nào ở thư mục gốc. Làm lối tắt thì chuột phải `OCR-TiengViet.exe` → *Send to* → *Desktop*; lối tắt dạng này có thể vẫn bị chặn nếu file còn mang dấu «tải từ Internet» (khi đó Unblock `.zip` rồi giải nén lại).
- Bố cục: `OCR-TiengViet.exe`, `python311.dll`, `DLLs\`, `Lib\`, `python311._pth` (Python) và `app\` (mã nguồn; `app\tools\tesseract`, `app\models\tessdata_best`).

Đã kiểm tra trên máy bật Smart App Control: giải nén vào thư mục có dấu tiếng Việt, gắn dấu «tải từ Internet» lên mọi file, bấm đúp `OCR-TiengViet.exe` → app mở, OCR bằng Tesseract, tải Vintern (thư viện → model) rồi OCR bằng Vintern đều chạy.

### Nội dung và cách giảm dung lượng

`dist\OCR-TiengViet.zip` chứa app, Python, Tesseract và dữ liệu tiếng Việt (`vie`, `vie_agri` và `vie_agri150`). **Không chứa Vintern** – cả thư viện (PyTorch, transformers…) lẫn model. Muốn đóng thêm dữ liệu Tesseract khác thì sửa `TESSDATA_BUNDLE` trong `installer\build_installer.py`.

Để file nhẹ, script bỏ những phần app không dùng: 25 DLL của Tesseract chỉ dành cho công cụ huấn luyện (ICU, pango, cairo… 44 MB, giữ đúng các DLL mà `tesseract.exe` nạp, dò bằng gói `pefile`), bộ phân tích bố cục của PyMuPDF (50 MB), thư mục test và file `.pyi`. Việc build cần mạng lần đầu (hoặc khi đổi phiên bản thư viện trong `.venv`) để hỏi PyPI / download.pytorch.org địa chỉ và sha256 của từng wheel; kết quả lưu đệm ở `installer\vintern_wheels.json`.

### Trong app

- Mở app lên thì model **Tesseract** với dữ liệu **`vie_agri` – Văn bản Agribank** được chọn sẵn. Nút **⬆ Cập nhật vie_agri.traineddata…** (dưới ô *Dữ liệu huấn luyện*) cho chọn file `.traineddata` mới xuất từ phần huấn luyện (tên file nào cũng được): app chạy thử file đó với Tesseract, hợp lệ thì thay `app\models\tessdata_best\vie_agri.traineddata` (bản cũ giữ thành `vie_agri.traineddata.bak`) và hiện ngày giờ của bản đang dùng.
- Máy chưa có Vintern thì app hiện nút **Tải Vintern (khoảng 4 GB)**, gồm 3 bước: tải thư viện (~240 MB, đúng các wheel ghi trong `vintern_wheels.json`, kiểm sha256), giải nén vào `app\vintern_libs`, tải model 3,5 GB từ Hugging Face. Có thanh tiến độ và nút *Dừng tải*; tải dở thì bấm tải tiếp, phần đã tải được giữ lại. Tải xong app tự nạp model, sau đó Vintern chạy không cần mạng. Thư mục đặt app quá sâu (đường dẫn dài nhất sau giải nén vượt 259 ký tự) thì app báo ngay trước khi tải và chỉ cách chép ra gần ổ đĩa. Sau khi tải, app chiếm khoảng 4,6 GB.

### Bộ cài Setup.exe (tuỳ chọn, máy không bật Smart App Control)

`build_installer.py --setup` dựng thêm `dist\OCR-TiengViet-Setup.exe` (khoảng 70 MB) bằng Inno Setup 6: cài cho tài khoản đang dùng (`%LOCALAPPDATA%\Programs\OCR-TiengViet`), không cần quyền quản trị, có Start menu và trình gỡ (`go_cai_dat.bat` khi `unins000.exe` bị chặn). File này **chưa có chữ ký số**: SmartScreen có thể báo "Windows protected your PC" (bấm *More info* → *Run anyway*) và Smart App Control sẽ chặn hẳn; muốn chạy chắc chắn ở mọi máy thì phải ký bằng chứng thư ký mã (code signing). Cài im lặng: `OCR-TiengViet-Setup.exe /VERYSILENT`.

Cần cài sẵn trên máy dùng để đóng gói: `.venv` như mục *Cài lại từ đầu*, Tesseract bản đầy đủ của UB Mannheim, và (chỉ khi dùng `--setup`) Inno Setup 6 (`winget install --id JRSoftware.InnoSetup -e`).

## Cấu trúc

| File | Vai trò |
|---|---|
| `app.py` | Server FastAPI + hàng đợi xử lý |
| `finetune_web.py`, `static/finetune.html` | Trang Huấn luyện Tesseract (chỉ có khi chạy từ mã nguồn, bản cài đặt không kèm) |
| `ocr_engine.py` | Vintern: nạp model, cắt ảnh thành ô, chạy OCR |
| `vintern_libs.py` | Bản cài đặt: tải và giải nén thư viện của Vintern (PyTorch, transformers…) theo `vintern_wheels.json` vào `vintern_libs\` |
| `tesseract_engine.py` | Tesseract: gọi `tesseract.exe`, nối dòng |
| `spell_correct.py` | Sửa chính tả sau OCR: gọi ChinhtaAI ở tiến trình riêng, chọn chỗ tự sửa / đánh dấu |
| `dictionaries/` | Từ điển nghiệp vụ cho bước sửa chính tả (`agribank.txt`) |
| `chinhta_worker.py` | Chạy `worker.py` của ChinhtaAI kèm bản vá tốc độ và lỗi (chạy bằng Python nhúng của ChinhtaAI) |
| `docx_export.py` | Chuyển kết quả (markdown đơn giản, bảng) thành .docx |
| `xlsx_export.py` | Xuất .xlsx từ file Word vừa dựng: chữ và bảng trên một trang tính, số và ngày trong bảng tính được |
| `nd30_docx.py` | Xuất .docx căn chỉnh theo thể thức (nhận dạng khối tiêu đề, tên loại, căn cứ, Điều, khối chữ ký) |
| `bang_bieu.py` | Tìm bảng kẻ khung trên ảnh trang, xếp chữ OCR vào ô, ghi bảng markdown (ô gộp `<<` / `^^`) |
| `kieu_van_ban.py`, `kieu_van_ban/` | Quy chuẩn thể thức: định nghĩa chung (`kieu_co_san.json`), đọc / ghi cấu hình, tự nhận biết |
| `kiem_tra_dong_bo.py` | Kiểm tra bản Python, bản .NET và add-in Word còn khớp nhau |
| `addin/` | Add-in Word «HNA Văn bản» (portable): chuẩn hóa thể thức, OCR, chính tả ngay trong Word; xem [addin/README.md](addin/README.md) |
| `static/kieu.js`, `static/kieu.css` | Màn hình «Cài đặt mẫu thể thức» của giao diện web |
| `static/index.html` | Giao diện |
| `download_model.py` | Tải model về `models/` (model đã đủ file thì bỏ qua, không dùng mạng): `download_model.py vintern`, `download_model.py tesseract`, hoặc không ghi gì để tải cả hai |
| `run_app.bat`, `tai_model.bat` | Mở app / tải model (bấm đúp) |
| `finetune/` | `ft.py`: bộ lệnh fine-tune Tesseract; `langdata/`: văn bản huấn luyện; `data/`: dữ liệu của bạn |
| `installer/` | `build_installer.py` gom file và gọi Inno Setup; `ocr_tieng_viet.iss` là kịch bản cài đặt |
| `samples/` | Ảnh và PDF mẫu để thử nhanh |

## Cài lại từ đầu (nếu cần)

Máy này bật **Smart App Control**, nên chỉ chạy được chương trình có chữ ký số hoặc đã có uy tín:

- Python: dùng bản chính thức từ python.org. Bản Python do `uv` tự tải bị chặn.
- Tesseract: dùng bộ cài của UB Mannheim (có chữ ký). Gói Python `tesserocr` bị chặn nên app gọi thẳng `tesseract.exe`.

```
winget install --id Python.Python.3.11 -e --scope user
"%LOCALAPPDATA%\Programs\Python\Python311\python.exe" -m venv .venv
uv pip install --python .venv\Scripts\python.exe torch==2.5.1 torchvision==0.20.1 --index-url https://download.pytorch.org/whl/cpu
uv pip install --python .venv\Scripts\python.exe -r requirements.txt
winget install --id UB-Mannheim.TesseractOCR -e
.venv\Scripts\python.exe download_model.py
```

App tìm `tesseract.exe` lần lượt ở: biến môi trường `TESSERACT_EXE`, `tools\tesseract\`, `%LOCALAPPDATA%\Programs\Tesseract-OCR\` (đang cài ở đây), `C:\Program Files\Tesseract-OCR\`, rồi `PATH`.
