# OCR tiếng Việt – PDF / Ảnh → Word (chạy CPU)

Web app nhỏ để thử và so sánh OCR tiếng Việt. Đưa file PDF hoặc ảnh vào, app nhận dạng từng trang rồi xuất ra file Word (.docx).
Mọi thứ chạy trên máy, không gửi dữ liệu ra ngoài.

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

## Fine-tune Tesseract

Thư mục `finetune/` có sẵn môi trường để huấn luyện tiếp model `vie` trên dữ liệu của bạn (chạy bằng CPU): nhập dataset có sẵn, hoặc sinh / cắt ảnh dòng chữ, rồi huấn luyện, đo và xuất model. Model xuất ra tự hiện trong app ở ô **Dữ liệu huấn luyện** khi chọn Tesseract.

Cách dễ nhất là dùng trang web: bấm **Huấn luyện Tesseract →** ở góc trên trang OCR (hoặc mở <http://127.0.0.1:8686/finetune>). Trang này nhập / sửa dữ liệu, huấn luyện, đo, xuất model bằng nút bấm. Hướng dẫn: [finetune/README.md](finetune/README.md).

```
.venv\Scripts\python.exe finetune\ft.py check
```

## Đóng gói thành file cài đặt

**Bấm đúp `tao_bo_cai.bat`** ở thư mục gốc (khoảng 1–3 phút). Script này:

1. Xuất lại model fine-tune `vie_agri` nếu checkpoint (`finetune\work\checkpoints\vie_agri_checkpoint`) mới hơn file `models\tessdata_best\vie_agri.traineddata`. Nếu lúc đó đang huấn luyện (`lstmtraining` đang chạy), script hỏi có xuất từ checkpoint giữa chừng không; mặc định dùng bản đã xuất trước đó.
2. Gom app, Python, thư viện, Tesseract và dữ liệu tiếng Việt vào `build\stage`.
3. **Chạy thử** bản đó bằng chính Python và thư viện của bộ cài (`installer\kiem_tra_ban_cai.py`): OCR bằng Tesseract một ảnh PNG, một PDF và một PDF scan 300 dpi, rồi xuất Word. Thiếu gói nào (ví dụ `numpy` – chỉ có khi đã tải Vintern) thì dừng, **không** tạo Setup.
4. Biên dịch bằng Inno Setup ra `dist\OCR-TiengViet-Setup.exe`, sau đó mở thư mục `dist`.

Chạy tay: `.venv\Scripts\python.exe installer\build_installer.py --refresh-finetune` (bỏ `--refresh-finetune` nếu không muốn xuất lại model).

`dist\OCR-TiengViet-Setup.exe` (khoảng 70 MB) chứa app, Python, Tesseract và dữ liệu tiếng Việt (`vie` và `vie_agri`). **Không chứa Vintern** – cả thư viện (PyTorch, transformers…) lẫn model. Muốn đóng thêm model Tesseract khác thì sửa `TESSDATA_BUNDLE` trong `installeruild_installer.py`.

Để bộ cài nhẹ, script bỏ những phần app không dùng: 25 DLL của Tesseract chỉ dành cho công cụ huấn luyện (ICU, pango, cairo… 44 MB, giữ đúng các DLL mà `tesseract.exe` nạp, dò bằng gói `pefile`), bộ phân tích bố cục của PyMuPDF (50 MB), thư mục test và file `.pyi`. Nén LZMA2 từ điển 256 MB. Việc build cần mạng lần đầu (hoặc khi đổi phiên bản thư viện trong `.venv`) để hỏi PyPI / download.pytorch.org địa chỉ và sha256 của từng wheel; kết quả lưu đệm ở `installerintern_wheels.json`.

- Bộ cài không hỏi chọn model: cài là dùng được Tesseract ngay, **không cần mạng**. Dung lượng sau khi cài khoảng 0,25 GB.
- Chỉ cài cho tài khoản đang dùng (vào `%LOCALAPPDATA%\Programs\OCR-TiengViet`), **không cần quyền quản trị**, không hiện hộp thoại UAC.
- Mở app lên thì model **Tesseract** với dữ liệu **`vie_agri` – Văn bản Agribank** được chọn sẵn. Nút **⬆ Cập nhật vie_agri.traineddata…** (dưới ô *Dữ liệu huấn luyện*) cho chọn file `.traineddata` mới xuất từ phần huấn luyện (tên file nào cũng được): app chạy thử file đó với Tesseract, hợp lệ thì thay `models\tessdata_best\vie_agri.traineddata` (bản cũ giữ thành `vie_agri.traineddata.bak`) và hiện ngày giờ của bản đang dùng.
- Máy chưa có Vintern thì app hiện nút **Tải Vintern (khoảng 4 GB)**, gồm 3 bước: tải thư viện (~240 MB, đúng các wheel ghi trong `vintern_wheels.json`, kiểm sha256), giải nén vào thư mục `vintern_libs`, tải model 3,5 GB từ Hugging Face. Có thanh tiến độ và nút *Dừng tải*; tải dở thì bấm tải tiếp, phần đã tải được giữ lại. Tải xong app tự nạp model, sau đó Vintern chạy không cần mạng. Sau khi tải, app chiếm khoảng 4,6 GB.
- Cài im lặng: `OCR-TiengViet-Setup.exe /VERYSILENT`.
- Gỡ cài đặt (mục **Gỡ cài đặt** trong Start menu, hoặc `go_cai_dat.bat` trong thư mục cài) xoá app và model, giữ lại thư mục `outputs` chứa các file Word đã xuất. Trên máy bật Smart App Control, trình gỡ mặc định `unins000.exe` bị chặn nên `go_cai_dat.bat` tự chuyển sang xoá trực tiếp.
- File Setup **chưa có chữ ký số**. Windows SmartScreen có thể hiện cảnh báo "Windows protected your PC" (bấm *More info* → *Run anyway*). Máy bật Smart App Control thì xét từng file và không đoán trước được: trên máy dùng để đóng gói, bản dựng đầu tiên chạy được còn bản dựng lại ngay sau đó bị chặn. Muốn chạy chắc chắn ở mọi máy thì phải ký file bằng chứng thư ký mã (code signing).
- Cần cài sẵn trên máy dùng để đóng gói: `.venv` như mục *Cài lại từ đầu*, Tesseract, và Inno Setup 6 (`winget install --id JRSoftware.InnoSetup -e`).

## Cấu trúc

| File | Vai trò |
|---|---|
| `app.py` | Server FastAPI + hàng đợi xử lý |
| `finetune_web.py`, `static/finetune.html` | Trang Huấn luyện Tesseract (chỉ có khi chạy từ mã nguồn, bản cài đặt không kèm) |
| `ocr_engine.py` | Vintern: nạp model, cắt ảnh thành ô, chạy OCR |
| `vintern_libs.py` | Bản cài đặt: tải và giải nén thư viện của Vintern (PyTorch, transformers…) theo `vintern_wheels.json` vào `vintern_libs\` |
| `tesseract_engine.py` | Tesseract: gọi `tesseract.exe`, nối dòng |
| `docx_export.py` | Chuyển kết quả (markdown đơn giản, bảng) thành .docx |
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
