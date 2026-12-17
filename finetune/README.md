# Fine-tune Tesseract tiếng Việt

Huấn luyện tiếp model `vie` (tessdata_best) trên dữ liệu của bạn để giảm lỗi ở loại tài liệu cụ thể.
Chạy bằng CPU (Tesseract không huấn luyện được bằng GPU).

## Cách dễ nhất: trang web

Mở app như bình thường (`run_app.bat`), bấm **Huấn luyện Tesseract →** ở góc trên trang OCR,
hoặc vào thẳng <http://127.0.0.1:8686/finetune>. Trang này làm được mọi bước bên dưới bằng nút bấm:

| Mục trên trang | Làm gì |
|---|---|
| **1. Dữ liệu** | Xem các bộ dữ liệu; **So với OCR** (cho model đọc lại từng dòng để tìm đáp án nghi sai); **Xem / sửa** từng dòng (ảnh + ô chữ, Enter để lưu và sang dòng sau, lọc dòng có ký tự lạ hoặc dòng lệch với OCR); xoá. Thêm dữ liệu bằng 3 cách: nhập dataset có sẵn (gõ đường dẫn trên máy hoặc tải lên file `.zip`), cắt từ tài liệu PDF/ảnh, sinh từ phông chữ |
| **2. Chuẩn bị dữ liệu** | Tick các bộ dữ liệu sẽ dùng rồi bấm nút. Trang báo khi dữ liệu đã sửa mà chưa chuẩn bị lại, và tự điền số vòng gợi ý cho bước 3 |
| **3. Huấn luyện** | Đặt tên model, chọn **Học từ model** (model gốc `vie` hoặc một model đã fine-tune như `vie_ft`), số vòng; thấy thời gian ước tính. Bảng bên dưới cho biết mỗi model học từ đâu và đã học tới vòng nào |
| **4. Đo, xuất và dùng thử** | Đo trên tập kiểm tra (bảng từng bộ dữ liệu, chỗ tốt hơn tô xanh), xuất model sang trang OCR, chấm benchmark 14 ảnh; xoá model đã xuất |
| Khung bên phải | Việc đang chạy: tiến độ, thời gian còn lại, nhật ký, nút **Dừng** |

- Mỗi lúc chạy một việc. Đóng trang không dừng việc đang chạy; mở lại trang là thấy tiếp.
- Bấm Dừng khi đang huấn luyện thì kết quả giữ tới lần lưu gần nhất (mỗi 100 vòng); bấm huấn luyện lại cùng tên và số vòng là học tiếp.
- Mẫu, bộ dữ liệu, model xoá trên trang được chuyển vào `finetune\trash\`, không mất hẳn.
- Trong lúc huấn luyện máy chạy nặng, OCR ở trang kia sẽ chậm hơn.

Phần còn lại của tài liệu này mô tả các bước bằng dòng lệnh – trang web chạy đúng các lệnh đó.

## Dùng bằng dòng lệnh

**Mọi lệnh gõ trong cửa sổ dòng lệnh (cmd hoặc PowerShell) đang đứng ở thư mục gốc của dự án**, tức thư mục có `app.py`:

```
cd /d "E:\ProjectWeb\OCR VINTERN"
```

## Có sẵn những gì

| Thứ | Ở đâu |
|---|---|
| Công cụ huấn luyện (`lstmtraining`, `lstmeval`, `combine_tessdata`) | Đi kèm bản Tesseract 5.4 đã cài, cạnh `tesseract.exe` |
| Model gốc đã tách sẵn (mạng LSTM, bảng ký tự) | `finetune\work\base\` |
| Văn bản huấn luyện tiếng Việt của Tesseract (280 nghìn dòng) | `finetune\langdata\vie.training_text` |
| Bộ dữ liệu `times_arial` (6.000 dòng sinh từ phông Times New Roman, Arial) | `finetune\data\times_arial\` |
| Model đã huấn luyện từ bộ đó | `models\tessdata_best\vie_ft.traineddata` |
| Bộ lệnh | `finetune\ft.py` |

Kiểm tra môi trường bất cứ lúc nào:

```
.venv\Scripts\python.exe finetune\ft.py check
```

---

## Huấn luyện bằng dataset của bạn – từng bước

Ví dụ xuyên suốt: dataset nằm ở `D:\dataset_hoadon`, đặt tên bộ dữ liệu là `hoadon`, model mới tên `vie_hd`.

### Bước 1. Xem dataset có dùng được không

Tesseract học từ **ảnh một dòng chữ kèm đúng dòng chữ đó**. Mỗi mẫu phải là:

- một ảnh chỉ chứa **một dòng** chữ (cắt sát dòng, chừa lề vài điểm ảnh), và
- đoạn chữ khớp **chính xác từng ký tự** với ảnh: đúng hoa/thường, đúng dấu, đúng dấu câu, đúng khoảng trắng.

| Dataset của bạn có dạng | Dùng được không |
|---|---|
| Ảnh từng dòng chữ + chữ của từng dòng | **Dùng được ngay** – sang bước 2 |
| Ảnh từng từ + chữ của từng từ | Dùng được, nhưng kém hơn ảnh dòng (model không học được khoảng cách giữa các từ) |
| Ảnh cả trang + văn bản cả trang | **Chưa dùng được trực tiếp**: phải cắt ra từng dòng. Dùng lệnh `cut` (mục *Tạo dataset từ tài liệu thật* bên dưới), rồi chép đúng chữ từ văn bản cả trang vào từng dòng |
| Ảnh có khung toạ độ từng dòng/từ (kiểu ảnh biển hiệu, hoá đơn có file toạ độ) | Phải cắt theo khung trước. Định dạng loại này mỗi nơi một kiểu, cần viết thêm một đoạn chuyển đổi riêng |
| Chữ viết tay | Dùng được về kỹ thuật, nhưng Tesseract vốn yếu với chữ viết tay; fine-tune giúp ít |

Số lượng: tối thiểu vài trăm dòng; 1.000–5.000 dòng là tốt. Chất lượng đáp án quan trọng hơn số lượng: đáp án gõ sai thì model học luôn cái sai.

### Bước 2. Đưa dataset vào bằng lệnh `import`

Lệnh `import` nhận 4 dạng phổ biến, chép ảnh vào `finetune\data\<tên>\` và chuẩn hoá đáp án.
**Dataset gốc của bạn không bị sửa hay xoá.**

**Dạng A – thư mục chứa ảnh và file chữ cùng tên** (thư mục con cũng được quét):

```
D:\dataset_hoadon\
    dong_0001.jpg      dong_0001.txt        (hoặc dong_0001.gt.txt)
    dong_0002.png      dong_0002.txt
```

```
.venv\Scripts\python.exe finetune\ft.py import D:\dataset_hoadon --name hoadon
```

**Dạng B – file `.tsv` hoặc `.txt`**, mỗi dòng: `đường dẫn ảnh` + phím **Tab** + `chữ` (kiểu PaddleOCR):

```
images/0001.png	CÔNG TY TNHH THƯƠNG MẠI HOÀNG PHÁT
images/0002.png	Địa chỉ: 45 Lê Duẩn, quận Hải Châu
```

```
.venv\Scripts\python.exe finetune\ft.py import D:\dataset_hoadon\labels.tsv --name hoadon
```

**Dạng C – file `.csv`** có dòng tiêu đề. Cột ảnh tên là một trong `image, image_path, img, file, filename, file_name, path`;
cột chữ là một trong `text, label, gt, ground_truth, transcription, content`. Không có tiêu đề thì cột 1 là ảnh, cột 2 là chữ.

```
file_name,text
images/0001.png,CÔNG TY TNHH THƯƠNG MẠI HOÀNG PHÁT
images/0002.png,"Địa chỉ: 45 Lê Duẩn, quận Hải Châu"
```

**Dạng D – file `.jsonl`** (mỗi dòng một bản ghi) hoặc `.json` (một danh sách bản ghi), tên khoá như dạng C:

```
{"image": "images/0001.png", "text": "CÔNG TY TNHH THƯƠNG MẠI HOÀNG PHÁT"}
```

Đường dẫn ảnh trong file nhãn tính từ thư mục chứa file nhãn. Nếu ảnh nằm chỗ khác, thêm `--root D:\thu_muc_anh`.
Muốn gộp thêm vào bộ đã nhập trước đó, thêm `--append`.

**Dataset đã chia sẵn train / val / test** (dạng A, ảnh nằm trong các thư mục con `train\`, `val\`, `test\`): nhập cả thư mục cha.
Dòng trong thư mục con tên `test`, `val`, `valid`, `validation`, `eval`, `dev` hoặc `kiem_tra` được ghi nhớ
(`finetune\data\<tên>\eval_list.txt`) và **luôn nằm trong tập kiểm tra**; phần còn lại để huấn luyện.
Nên giữ cách chia của người làm dataset, nhất là khi họ chia theo trang/tài liệu: chia ngẫu nhiên từng dòng thì các dòng
cùng một trang rơi vào cả hai tập, số đo đẹp hơn thực tế.

File nhãn phải lưu mã **UTF-8**. Với Excel: *Save As* → *CSV UTF-8 (Comma delimited)*.
Dataset dạng khác (ví dụ file `.parquet` của Hugging Face) thì cần chuyển về một trong 4 dạng trên trước.

### Bước 3. Đọc báo cáo của lệnh `import`

Ví dụ:

```
Da nhap 1840 dong vao E:\ProjectWeb\OCR VINTERN\finetune\data\hoadon
       3 dong  bo qua: dap an co nhieu dong (Tesseract chi hoc anh MOT dong chu)
       2 dong  bo qua: khong thay file anh
      12 dong  CANH BAO: co ky tu model khong biet - lenh lstmf se bo qua cac dong nay
          ky tu la hay gap: ₫(9) ½(3)
```

| Thông báo | Nên làm gì |
|---|---|
| `dap an co nhieu dong` | Ảnh đó chứa nhiều dòng – cần cắt lại thành từng dòng, hoặc bỏ |
| `khong thay file anh` | Sai đường dẫn trong file nhãn; thử thêm `--root` |
| `anh cao hon rong` | Có thể là ảnh nhiều dòng hoặc chữ dọc – mở vài ảnh kiểm tra |
| `ky tu model khong biet` | Model gốc chỉ biết 267 ký tự; dòng chứa ký tự khác (vd `₫`) sẽ bị bỏ khi huấn luyện. Nếu nhiều dòng bị bỏ vì một ký tự, có thể sửa đáp án thay ký tự đó (vd `₫` → `đ`) cho khớp cách model sẽ đọc |

Dấu gạch dài `–` và dấu ba chấm `…` được tự đổi thành `-` và `...`. Chữ có dấu được tự chuẩn hoá về dạng dựng sẵn (NFC).

**Nên mở thư mục `finetune\data\hoadon\` xem ngẫu nhiên chục cặp ảnh – chữ** để chắc ảnh đúng một dòng và chữ khớp ảnh.

#### Tìm đáp án nghi sai: so với OCR

```
.venv\Scripts\python.exe finetune\ft.py review --name hoadon
```

Model (mặc định `vie_ft`, đổi bằng `--model`) đọc lại mọi dòng rồi so với đáp án; kết quả ghi ở `finetune\data\hoadon\ocr_review.tsv`.
Trên trang web: bấm **So với OCR** ở bảng bộ dữ liệu – xong sẽ tự mở danh sách dòng lệch, lệch nhiều nhất lên đầu,
chỗ OCR khác đáp án tô đỏ (`∧` = OCR thiếu chữ có trong đáp án). Nút **Dùng chữ này** chép chữ OCR vào ô đáp án để sửa tiếp, Enter để lưu.

Dòng lệch **không chắc là đáp án sai** – model cũng đọc sai. Nhưng đây là cách nhanh nhất để thấy:
- đáp án gõ sai (OCR đọc đúng mà đáp án khác) → sửa đáp án;
- ảnh cắt hỏng: dính nửa dòng trên/dưới, hai dòng trong một ảnh, có con dấu/chữ ký đè, ảnh chỉ toàn dấu chấm `.....` → **Xoá**;
- dòng thật sự khó (scan mờ, chữ nghiêng) → giữ nguyên, đây là chỗ model cần học.

### Bước 4. Chuyển thành dữ liệu huấn luyện

```
.venv\Scripts\python.exe finetune\ft.py lstmf
```

Lệnh này lấy **mọi bộ dữ liệu** trong `finetune\data\` (`hoadon` và cả `times_arial` có sẵn), tạo file `.lstmf`,
và để riêng khoảng 10% mỗi bộ làm **tập kiểm tra** – những dòng model không bao giờ được học, dùng để chấm điểm.

- **Nên giữ `times_arial` đi kèm**: trộn dữ liệu chung với dữ liệu riêng giúp model không quên cách đọc chữ in thông thường.
  Muốn chỉ dùng dữ liệu của bạn: `ft.py lstmf --data hoadon`.
- Cách chia được **ghi nhớ** (`finetune\work\eval_members.txt`, `train_members.txt`): dòng đã ở tập kiểm tra thì luôn ở tập kiểm tra,
  kể cả khi bạn thêm dữ liệu rồi chạy lại. Nhờ vậy số đo của các model khác nhau so được với nhau.
- Cuối lệnh có gợi ý số vòng lặp, ví dụ `Goi y:  ft.py train --iterations 11000 (khoang 20 phut tren may nay)`.

### Bước 5. Đo model hiện có trước khi huấn luyện

```
.venv\Scripts\python.exe finetune\ft.py eval --name vie_hd
```

Ra bảng tỉ lệ lỗi trên tập kiểm tra, **tách riêng từng bộ dữ liệu**:

```
  Bo du lieu             So dong                   goc (vie)          fine-tune (vie_hd)
  tat ca                     784    CER   7.12%  WER  18.40%
  hoadon                     184    CER   4.95%  WER  12.10%
  times_arial                600    CER   7.86%  WER  20.34%
```

Cách đo: Tesseract đọc từng ảnh dòng của tập kiểm tra, rồi so với đáp án (cùng cách tính với benchmark).
CER = tỉ lệ ký tự sai, WER = tỉ lệ từ sai; **càng thấp càng tốt**. Hàng quan trọng nhất là hàng bộ dữ liệu của bạn (`hoadon`):
đó là mức model gốc đang sai trên loại tài liệu của bạn. Lúc này chưa huấn luyện nên chỉ có cột model gốc.

### Bước 6. Huấn luyện

```
.venv\Scripts\python.exe finetune\ft.py train --name vie_hd --iterations 11000
```

- Dùng **tên mới** (`--name vie_hd`) để không ghi đè `vie_ft` đang dùng.
- Mỗi vòng lặp học một dòng; máy này chạy khoảng 9 vòng/giây (11.000 vòng ≈ 20 phút).
- Màn hình in tiến độ mỗi 100 vòng: `BCER train` là tỉ lệ lỗi ký tự trên dữ liệu đang học, thường giảm dần.
- Đóng cửa sổ hoặc Ctrl+C giữa chừng thì chạy lại **đúng lệnh đó** – nó tiếp tục từ lần lưu gần nhất.
- Muốn học thêm sau khi xong: chạy lại với số vòng lớn hơn (`--iterations 15000` là học tiếp tới vòng 15.000).
- Đổi dữ liệu và muốn học lại từ đầu: thêm `--fresh`.

#### Học tiếp từ model đã fine-tune (vd `vie_ft`)

Mặc định model mới bắt đầu từ model gốc `vie`. Muốn model mới kế thừa những gì `vie_ft` đã học (phông Times New Roman, Arial)
rồi học thêm dữ liệu của bạn, thêm `--from vie_ft`:

```
.venv\Scripts\python.exe finetune\ft.py train --name vie_hd --from vie_ft --iterations 5000
```

Trên trang web: ở bước 3 chọn **Học từ model** = `vie_ft`.

- `vie_ft` giữ nguyên, kết quả ghi vào model mới `vie_hd`. Model mới đếm vòng lặp từ 0, nên `--iterations 5000` là học thêm 5.000 vòng.
- Model nguồn có thể là model đang có kết quả huấn luyện trong `finetune\work\checkpoints\`, hoặc chỉ là một file `.traineddata` đã xuất trong `models\tessdata_best\` (kể cả file người khác gửi, miễn là bản *best*/float).
- Vì xuất phát từ model đã tốt, thường cần ít vòng hơn học từ model gốc.
- Vẫn nên trộn bộ `times_arial` vào bước 4, để model không quên phần đã học. Tập kiểm tra cũ của `times_arial` vẫn giữ nguyên, nên con số so được.
- `--from` chỉ có tác dụng khi bắt đầu model mới. Chạy lại `vie_hd` sau đó là học tiếp chính nó; muốn đổi điểm xuất phát thì thêm `--fresh` hoặc đặt tên khác.
- Chỉ muốn `vie_ft` học thêm vòng trên cùng dữ liệu thì không cần `--from`: `ft.py train --name vie_ft --iterations 12000` (đang ở 9.000) – nhưng làm vậy sẽ thay đổi chính `vie_ft`.

### Bước 7. Đo lại

```
.venv\Scripts\python.exe finetune\ft.py eval --name vie_hd
```

```
  Bo du lieu             So dong                   goc (vie)          fine-tune (vie_hd)
  tat ca                     784    CER   7.12%  WER  18.40%    CER   0.61%  WER   1.52%
  hoadon                     184    CER   4.95%  WER  12.10%    CER   0.83%  WER   2.20%
  times_arial                600    CER   7.86%  WER  20.34%    CER   0.54%  WER   1.40%
```

(Số trong ví dụ là minh hoạ.) Nếu model học từ một model đã fine-tune (`--from vie_ft`), bảng có thêm cột `nguon (vie_ft)` đứng giữa,
để thấy model mới có tốt hơn chính model nó học tiếp hay không. Muốn so với một model bất kỳ: `ft.py eval --name vie_hd --compare vie_ft`.

Cách đọc:

- Hàng `hoadon` cột fine-tune **thấp hơn rõ** cột gốc → model học được.
- Hàng `times_arial` không được tăng nhiều so với model trước → model không quên chữ in thông thường.
- Hàng `hoadon` giảm ít hoặc tăng → dữ liệu có vấn đề (đáp án sai, ảnh nhiều dòng) hoặc quá ít; xem lại bước 3.
- So nhiều lần huấn luyện: lần nào cho hàng của bạn thấp nhất thì chọn lần đó.

### Bước 8. Xuất model và thử trong app

```
.venv\Scripts\python.exe finetune\ft.py export --name vie_hd
```

Tạo `models\tessdata_best\vie_hd.traineddata`. Sau vài giây, trong app (http://127.0.0.1:8686):
chọn **Model OCR** = *Tesseract*, rồi ở ô **Dữ liệu huấn luyện** chọn `vie_hd – đã fine-tune`. Không cần khởi động lại app.

Chấm thêm trên bộ benchmark 14 ảnh (ảnh cả trang, khác dữ liệu huấn luyện):

```
.venv\Scripts\python.exe benchmark\run_benchmark.py --engines tesseract_ft --ft-model vie_hd
```

Kết quả ở `benchmark\KET_QUA.md`, cột `vie_hd`. Bộ benchmark là văn bản in phông Times/Arial; nếu tài liệu của bạn khác hẳn
(hoá đơn, biểu mẫu…), cách đo tốt nhất là thêm vài trang tài liệu thật của bạn vào `benchmark\data\` (cặp `ten.png` + `ten.txt`
gõ đáp án cả trang) – những trang này **không được** đưa vào dữ liệu huấn luyện.

### Tóm tắt cả quy trình

```
.venv\Scripts\python.exe finetune\ft.py import D:\dataset_hoadon\labels.tsv --name hoadon
.venv\Scripts\python.exe finetune\ft.py lstmf
.venv\Scripts\python.exe finetune\ft.py eval --name vie_hd
.venv\Scripts\python.exe finetune\ft.py train --name vie_hd --iterations 11000
.venv\Scripts\python.exe finetune\ft.py eval --name vie_hd
.venv\Scripts\python.exe finetune\ft.py export --name vie_hd
.venv\Scripts\python.exe benchmark\run_benchmark.py --engines tesseract_ft --ft-model vie_hd
```

---

## Bản quét thô (150 dpi đen trắng): `gen_scan150.py`

`models\tessdata_best\vie_agri150.traineddata` là `vie_agri` học thêm 16.000 vòng (ngày 17/12/2026) trên ba bộ dữ liệu do
`gen_scan150.py` sinh, đều làm thô thành 150 dpi đen trắng (80%) hoặc 200 dpi xám nén JPEG (20%):

| Bộ | Nội dung |
|---|---|
| `scan150_real` | 2.076 dòng cắt từ 4 PDF Agribank quét nét (>= 200 dpi). Nhãn là chữ `vie_agri` đọc ở độ phân giải gốc, chỉ giữ dòng chắc chắn: mọi từ độ tin cậy >= 80, trung bình >= 90, có trong từ điển, đọc lại riêng dòng ra đúng như vậy. Mỗi dòng 3 bản: như app thấy ở độ phân giải gốc + 2 bản làm thô |
| `scan150_synth` | 6.000 dòng vẽ bằng Times New Roman/Arial: câu lấy từ bộ trên, họ tên tiếng Việt, tiêu đề in hoa |
| `scan150_mu` | 6.000 dòng tập trung chữ có dấu mũ (â ê ô) không dấu thanh và có dấu thanh, **số lượng ngang nhau** |

Lệnh đã chạy (PDF nguồn không nằm trong kho):

```
.venv\Scripts\python.exe finetune\gen_scan150.py <các PDF quét nét> --synth 6000 --focus 6000 --seed 7
.venv\Scripts\python.exe finetune\ft.py lstmf --data scan150_real scan150_synth scan150_mu
.venv\Scripts\python.exe finetune\ft.py train --name vie_agri4 --from vie_agri --iterations 16000
.venv\Scripts\python.exe finetune\ft.py export --name vie_agri4     (rồi đổi tên file thành vie_agri150.traineddata)
```

Kinh nghiệm từ các lần thử: chỉ làm thô dòng thường (không có bộ `scan150_mu`) thì model gần như không học được gì – `vie_agri` đã
đọc đúng gần hết các dòng đó; bộ tập trung nghiêng về chữ không dấu thanh (6:4) thì model chuyển sang bỏ mất dấu thanh của chữ đúng
(`Đồng→Đông`, `Hiếu→Hiêu`). Ngưỡng nhị phân trong `degrade()` (135–200) được chỉnh cho nét chữ giống bản quét 150 dpi thật; làm mảnh
nét thì chữ đứt hẳn. Đừng đưa tài liệu dùng để đo vào bộ dữ liệu.

**Đã thử một model chung** cho cả bản quét thô lẫn nét (ngày 17/12/2026): thêm bộ `scan300_mu` – 7.000 dòng tập trung chữ mũ ở
300 dpi nét (`gen_scan150.py --sharp 7000`) – rồi học 20.000 vòng từ `vie_agri`. Số từ sai trên trang có đáp án:

| | 14 ảnh benchmark | 8 trang để chọn | 7 trang kiểm chứng |
|---|---:|---:|---:|
| Hai model (`vie_agri150` cho trang dưới 200 dpi, `vie_agri` cho trang nét) | 37 | 145 | 92 |
| Một model chung | 31 | 147 | 106 |

Model chung đọc ảnh benchmark tốt hơn nhưng thua trên trang kiểm chứng: hay mất gạch ngang của chữ Đ (`CĐCS→CDCS`, `Đà→Dà`), đọc sai
cột số thứ tự, và trên trang 300 dpi vẫn còn bỏ dấu thanh (`Đồng→Đông`). Vì vậy app vẫn dùng hai model.

App tự chọn model này cho trang dưới 200 dpi
(`tesseract_engine.LOWRES_MODELS`); số đo ở README chính, mục *Bản quét thô*.

## Tạo dataset khi chưa có

**Từ tài liệu thật (hiệu quả nhất cho đúng loại tài liệu đó).**

```
.venv\Scripts\python.exe finetune\ft.py cut hopdong.pdf trang2.png --name real
```

Lệnh này cắt từng dòng ra `finetune\data\real\` và ghi sẵn bản nháp đáp án do Tesseract đọc.
Bản nháp **có lỗi** (đó chính là lỗi cần sửa): mở từng file `.gt.txt`, sửa cho khớp với ảnh `.png`, xoá cặp file nào bị cắt hỏng.
Rồi làm tiếp từ bước 4.

**Sinh tự động từ phông chữ.**

```
.venv\Scripts\python.exe finetune\ft.py synth --count 3000
```

Sinh ảnh dòng chữ từ 18 phông Windows có đủ chữ tiếng Việt, có làm mờ, nhiễu, lệch nhẹ như bản scan.
Tuỳ chọn hay dùng: `--fonts times times-dam` (chỉ vài phông), `--upper 0.5` (nửa số dòng viết CHỮ IN HOA),
`--text vanban.txt` (dùng văn bản của bạn, mỗi dòng một câu), `--clean` (ảnh sạch), `--name` (tên bộ dữ liệu).
Bộ `times_arial` có sẵn được tạo bằng:

```
.venv\Scripts\python.exe finetune\ft.py synth --count 6000 --name times_arial --fonts times times-dam times-nghieng times-dam-nghieng arial arial-dam arial-nghieng --upper 0.3 --seed 7
```

## Tất cả các lệnh

| Lệnh | Việc làm |
|---|---|
| `check` | Kiểm tra công cụ và model gốc |
| `import <nguồn> --name <tên>` | Nhập dataset có sẵn (thư mục, `.tsv`, `.csv`, `.jsonl`, `.json`) |
| `cut <file...> --name <tên>` | Cắt tài liệu thật thành từng dòng, kèm bản nháp đáp án |
| `synth --count N --name <tên>` | Sinh ảnh dòng chữ từ phông chữ |
| `review --name <bộ> [--model <model>]` | Cho model đọc lại bộ dữ liệu, tìm đáp án nghi sai (xem trên web: Xem / sửa → Chỉ dòng lệch với OCR) |
| `lstmf [--data <tên...>]` | Chuyển dữ liệu thành dạng huấn luyện, chia tập huấn luyện / kiểm tra |
| `eval --name <model> [--compare <model khác>]` | Đo model gốc, model nguồn (nếu có) và model fine-tune trên tập kiểm tra, từng bộ dữ liệu |
| `train --name <model> --iterations N [--from <model>] [--fresh]` | Huấn luyện (chạy lại = học tiếp). `--from`: model mới bắt đầu từ một model đã fine-tune |
| `export --name <model>` | Xuất ra `models\tessdata_best\<model>.traineddata` – app tự thấy |

Mặc định `--name` của `train`, `eval`, `export` là `vie_ft`. Xem tuỳ chọn của từng lệnh: `ft.py <lệnh> -h`.

## Điều cần biết

- **Chỉ tin số đo trên dữ liệu chưa dùng để huấn luyện.** Tập kiểm tra của `eval` lấy từ cùng nguồn với dữ liệu huấn luyện, nên nó cho biết model học được, chưa cho biết model tốt hơn trên tài liệu khác. Muốn biết điều đó, đo trên tài liệu thật để riêng (`benchmark\`).
- **Huấn luyện quá tay làm model kém đi ở loại tài liệu khác.** Dừng khi CER trên tập kiểm tra không giảm nữa; giữ dữ liệu chung (`times_arial`) trộn kèm.
- **Bảng ký tự giữ nguyên** (267 ký tự của model gốc), nên không dạy thêm được ký tự mới như `₫`. Thêm ký tự mới cần cách huấn luyện khác (đổi lớp cuối của mạng), lâu hơn nhiều.
- **Không xoá `finetune\work\`**: trong đó có cách chia tập kiểm tra (`eval_members.txt`) và các lần huấn luyện dở (`checkpoints\`). Mất cách chia thì số đo cũ và mới không so được với nhau nữa.
- Tốc độ trên máy này (i5-12400F): khoảng 9 vòng lặp/giây khi huấn luyện; chuyển 6.000 dòng thành dữ liệu huấn luyện mất khoảng 1,5 phút.
