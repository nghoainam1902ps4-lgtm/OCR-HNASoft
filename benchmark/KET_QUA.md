# Kết quả đo OCR tiếng Việt

Đo ngày 17/12/2026 trên máy này (chỉ CPU), 14 ảnh thử trong `benchmark/data/`.
Thước đo là tỉ lệ lỗi, **càng thấp càng tốt**: CER tính theo ký tự, WER tính theo từ. Khác biệt về xuống dòng và ký hiệu markdown không bị tính là lỗi.

## Tổng hợp

| Nhóm ảnh | Số ảnh | Tesseract 5 (vie, tessdata_best) – CER | WER | Tesseract 5 (vie) + sửa chính tả AI – CER | WER | Tesseract 5 (vie_agri, fine-tune) – CER | WER | Tesseract 5 (vie_agri, fine-tune) + sửa chính tả AI – CER | WER | Vintern-1B-v3_5 (6 ô) – CER | WER |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Ảnh sạch | 6 | 0,9% | 3,6% | 0,4% | 1,3% | 0,3% | 0,5% | 0,3% | 0,4% | 13,1% | 16,5% |
| Bố cục | 4 | 0,5% | 2,6% | 0,3% | 1,6% | 0,1% | 0,5% | 0,1% | 0,4% | 13,9% | 14,4% |
| Ảnh xấu | 4 | 0,8% | 3,1% | 0,6% | 2,5% | 0,7% | 2,8% | 0,8% | 2,6% | 1,5% | 1,6% |
| **Tất cả** | 14 | 0,7% | 3,1% | 0,4% | 1,7% | 0,4% | 1,2% | 0,4% | 1,0% | 10,0% | 11,7% |

| | Tesseract 5 (vie, tessdata_best) | Tesseract 5 (vie) + sửa chính tả AI | Tesseract 5 (vie_agri, fine-tune) | Tesseract 5 (vie_agri, fine-tune) + sửa chính tả AI | Vintern-1B-v3_5 (6 ô) |
|---|---:|---:|---:|---:|---:|
| CER trung vị (ảnh điển hình) | 0,6% | 0,4% | 0,1% | 0,0% | 0,1% |
| Số ảnh đúng hoàn toàn (CER 0%) | 0/14 | 1/14 | 7/14 | 7/14 | 7/14 |
| Số ảnh bị bỏ sót trên 5% nội dung | 0/14 | 0/14 | 0/14 | 0/14 | 4/14 |
| CER nếu bỏ qua dấu thanh/dấu mũ | 0,2% | 0,2% | 0,2% | 0,2% | 10,0% |
| CER nếu không phân biệt hoa/thường | 0,7% | 0,4% | 0,3% | 0,3% | 7,2% |
| Thời gian trung bình mỗi ảnh | 0,9 s | 1,5 s | 0,8 s | 1,5 s | 35,2 s |

## Chi tiết từng ảnh

Cột *Độ dài* = số ký tự model trả về so với đáp án; thấp hơn 100% nhiều nghĩa là model bỏ sót chữ.

| Ảnh | Mô tả | Tesseract 5 (vie, tessdata_best) – CER | WER | Độ dài | Thời gian | Tesseract 5 (vie) + sửa chính tả AI – CER | WER | Độ dài | Thời gian | Tesseract 5 (vie_agri, fine-tune) – CER | WER | Độ dài | Thời gian | Tesseract 5 (vie_agri, fine-tune) + sửa chính tả AI – CER | WER | Độ dài | Thời gian | Vintern-1B-v3_5 (6 ô) – CER | WER | Độ dài | Thời gian |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| `01_times` | Times New Roman 13,5pt, văn bản hành chính | 0,6% | 2,7% | 100,0% | 0,7 s | 0,1% | 0,7% | 100,0% | 3,2 s | 0,0% | 0,0% | 100,0% | 0,7 s | 0,0% | 0,0% | 100,0% | 3,2 s | 0,0% | 0,0% | 100,0% | 31,3 s |
| `02_arial` | Arial 12,5pt, tin kinh tế nhiều con số | 0,7% | 3,1% | 100,0% | 0,7 s | 0,3% | 1,6% | 100,0% | 0,9 s | 0,5% | 0,8% | 100,0% | 0,7 s | 0,5% | 0,8% | 100,0% | 1,0 s | 0,3% | 1,6% | 100,0% | 33,0 s |
| `03_tahoma_nho` | Tahoma 8,5pt (chữ nhỏ), văn miêu tả | 0,9% | 0,8% | 99,1% | 0,6 s | 0,9% | 0,8% | 99,1% | 0,9 s | 1,3% | 2,5% | 99,1% | 0,6 s | 1,1% | 1,6% | 99,1% | 0,9 s | 0,0% | 0,0% | 100,0% | 40,1 s |
| `04_times_nghieng` | Times New Roman nghiêng 13,5pt | 1,0% | 4,4% | 100,0% | 0,6 s | 0,6% | 2,6% | 100,0% | 0,8 s | 0,0% | 0,0% | 100,0% | 0,6 s | 0,0% | 0,0% | 100,0% | 0,8 s | 0,0% | 0,0% | 100,0% | 29,8 s |
| `05_courier` | Courier New 11,5pt (đều nét như máy chữ) | 0,1% | 0,7% | 100,0% | 1,0 s | 0,0% | 0,0% | 100,0% | 1,2 s | 0,0% | 0,0% | 100,0% | 0,9 s | 0,0% | 0,0% | 100,0% | 1,1 s | 0,1% | 0,7% | 100,0% | 30,3 s |
| `06_in_hoa` | CHỮ IN HOA đậm có dấu | 2,1% | 9,7% | 100,2% | 0,8 s | 0,5% | 2,2% | 100,0% | 0,9 s | 0,0% | 0,0% | 100,0% | 0,6 s | 0,0% | 0,0% | 100,0% | 0,9 s | 78,4% | 96,8% | 61,0% | 18,6 s |
| `07_bieu_mau` | Biểu mẫu: họ tên, địa chỉ, số, mã, tiền | 0,8% | 4,7% | 100,2% | 0,7 s | 0,4% | 2,3% | 100,2% | 1,3 s | 0,0% | 0,0% | 100,0% | 0,6 s | 0,0% | 0,0% | 100,0% | 1,6 s | 0,0% | 0,0% | 100,0% | 53,6 s |
| `08_bang` | Bảng 6 hàng x 5 cột có kẻ khung | 0,3% | 1,4% | 100,0% | 0,7 s | 0,3% | 1,4% | 100,0% | 0,8 s | 0,0% | 0,0% | 100,0% | 0,5 s | 0,0% | 0,0% | 100,0% | 0,7 s | 0,0% | 0,0% | 100,0% | 31,2 s |
| `09_hai_cot` | Hai cột chữ cạnh nhau (đọc hết cột trái rồi cột phải) | 0,3% | 1,6% | 100,0% | 1,3 s | 0,3% | 1,2% | 100,0% | 1,7 s | 0,3% | 1,6% | 100,0% | 1,1 s | 0,3% | 1,2% | 100,0% | 1,9 s | 48,5% | 49,6% | 51,7% | 26,6 s |
| `10_a4_day_chu` | Trang A4 kín chữ (4 đoạn, ~470 từ), Times 11,5pt | 0,6% | 2,5% | 100,0% | 2,3 s | 0,3% | 1,4% | 100,0% | 4,1 s | 0,1% | 0,6% | 100,0% | 2,1 s | 0,1% | 0,4% | 100,0% | 3,8 s | 7,0% | 8,2% | 93,3% | 92,4 s |
| `11_scan_mo_nhieu` | Như 01 nhưng mờ + nhiễu hạt + lệch 1,2° + JPEG nén mạnh | 0,6% | 2,7% | 100,0% | 0,8 s | 0,4% | 2,0% | 100,0% | 1,3 s | 0,1% | 0,7% | 100,0% | 0,8 s | 0,1% | 0,7% | 100,0% | 1,3 s | 0,0% | 0,0% | 100,0% | 25,7 s |
| `12_phan_giai_thap` | Như 02 nhưng thu nhỏ còn 55% (khoảng 80 dpi) | 1,2% | 3,9% | 100,2% | 0,5 s | 1,0% | 3,1% | 100,2% | 1,1 s | 0,5% | 0,8% | 100,0% | 0,5 s | 0,5% | 0,8% | 100,0% | 1,0 s | 0,3% | 1,6% | 100,0% | 28,7 s |
| `13_anh_chup_nghieng` | Chụp bằng điện thoại: nghiêng 4°, ánh sáng không đều, hơi mờ | 0,9% | 4,1% | 100,2% | 0,7 s | 0,7% | 3,3% | 100,2% | 1,2 s | 2,2% | 9,8% | 100,0% | 0,7 s | 2,5% | 9,0% | 100,0% | 1,2 s | 5,6% | 4,9% | 94,4% | 24,9 s |
| `14_tuong_phan_thap` | Chữ xám nhạt trên nền xám (bản photo mờ) | 0,4% | 1,8% | 100,0% | 0,8 s | 0,4% | 1,8% | 100,0% | 1,1 s | 0,0% | 0,0% | 100,0% | 0,8 s | 0,0% | 0,0% | 100,0% | 1,2 s | 0,0% | 0,0% | 100,0% | 26,6 s |

## Vintern: 6 ô so với 12 ô (độ chi tiết ảnh)

Model tự chọn lưới ô theo tỉ lệ khung hình, nên mức 12 ô không phải lúc nào cũng dùng nhiều ô hơn. Trang A4 dọc (`10_a4_day_chu`) được chia 2×3 ô ở cả hai mức, kết quả giống hệt nhau.

| Ảnh | 6 ô – CER | WER | Thời gian | 12 ô – CER | WER | Thời gian |
|---|---:|---:|---:|---:|---:|---:|
| `03_tahoma_nho` | 0,0% | 0,0% | 40,1 s | 0,0% | 0,0% | 34,1 s |
| `10_a4_day_chu` | 7,0% | 8,2% | 92,4 s | 7,0% | 8,2% | 96,4 s |
| `12_phan_giai_thap` | 0,3% | 1,6% | 28,7 s | 0,3% | 1,6% | 67,2 s |

## Sửa chính tả sau OCR – Tesseract 5 (vie) + sửa chính tả AI

ChinhtaAI tự sửa **25** chỗ và đánh dấu **36** chỗ cần xem lại trên 14 ảnh. Các chỗ đã tự sửa (chữ OCR đọc → chữ đã sửa):

| Ảnh | OCR đọc | Đã sửa thành |
|---|---|---|
| `01_times` | Chính phú | Chính phủ |
| `01_times` | Thú trưởng | Thủ trưởng |
| `01_times` | Chú tịch | Chủ tịch |
| `02_arial` | Thồng kê | Thống kê |
| `02_arial` | ồn định | ổn định |
| `04_times_nghieng` | ảnh hướng | ảnh hưởng |
| `04_times_nghieng` | đới chứng | đối chứng |
| `05_courier` | thẳm quyền | thẩm quyền |
| `06_in_hoa` | TÀI SẲN | TÀI SẢN |
| `06_in_hoa` | CÔ PHÀN | CỔ PHẦN |
| `06_in_hoa` | CHỨNG TÔI | CHÚNG TÔI |
| `06_in_hoa` | THÔNG NHẮT | THỐNG NHẤT |
| `06_in_hoa` | TÀI SẲẢN | TÀI SẢN |
| `07_bieu_mau` | thành phô | thành phố |
| `07_bieu_mau` | chỉ nhánh | chi nhánh |
| `09_hai_cot` | đầy nhanh | đẩy nhanh |
| `10_a4_day_chu` | tiền độ | tiến độ |
| `10_a4_day_chu` | thầm quyền | thẩm quyền |
| `10_a4_day_chu` | vận chuyền | vận chuyển |
| `10_a4_day_chu` | ồn định | ổn định |
| `10_a4_day_chu` | đầy nhanh | đẩy nhanh |
| `10_a4_day_chu` | via hè | vỉa hè |
| `11_scan_mo_nhieu` | thắm quyền | thẩm quyền |
| `12_phan_giai_thap` | vồn | vốn |
| `13_anh_chup_nghieng` | via hè | vỉa hè |

Chỗ chỉ đánh dấu (không sửa):

| Ảnh | Chữ trong văn bản | Gợi ý | Loại |
|---|---|---|---|
| `01_times` | Ủy ban nhân | Ủy ban nhân dân | uncertain |
| `02_arial` | da giày | da dày | uncertain |
| `02_arial` | chỉ phí | chi phí | uncertain |
| `03_tahoma_nho` | gói | gối | spelling |
| `03_tahoma_nho` | nắm | năm | spelling |
| `03_tahoma_nho` | làn | làm | uncertain |
| `03_tahoma_nho` | biếc | bia | uncertain |
| `04_times_nghieng` | thầy | thấy | spelling |
| `04_times_nghieng` | trổ bông | trỗ bông | uncertain |
| `04_times_nghieng` | đắt | đất | spelling |
| `08_bang` | Tần | Tấn | spelling |
| `09_hai_cot` | dựng | dụng | spelling |
| `09_hai_cot` | da giày | da dày | uncertain |
| `09_hai_cot` | chỉ phí | chi phí | uncertain |
| `09_hai_cot` | ồn | ổn | spelling |
| `09_hai_cot` | quen | quên | spelling |
| `09_hai_cot` | thoăn | chăn | uncertain |
| `09_hai_cot` | nắm xôi | năm khô | uncertain |
| `09_hai_cot` | ngát | ngon | uncertain |
| `09_hai_cot` | làn nước | làng nước | uncertain |
| `09_hai_cot` | biếc | biệt | uncertain |
| `10_a4_day_chu` | da giày | da dày | uncertain |
| `10_a4_day_chu` | thoăn | thoáng | uncertain |
| `10_a4_day_chu` | nắm | năm | spelling |
| `10_a4_day_chu` | ngát | ngon | uncertain |
| `10_a4_day_chu` | làn nước | làng nước | uncertain |
| `10_a4_day_chu` | thầy | thấy | spelling |
| `10_a4_day_chu` | trổ bông | trỗ bông | uncertain |
| `11_scan_mo_nhieu` | Ủy ban nhân | Ủy ban nhân dân | uncertain |
| `11_scan_mo_nhieu` | tính | tỉnh | spelling |
| `12_phan_giai_thap` | da giày | da dày | uncertain |
| `12_phan_giai_thap` | chỉ phí | chi phí | uncertain |
| `13_anh_chup_nghieng` | ân | âm | uncertain |
| `13_anh_chup_nghieng` | làn nước | làng nước | uncertain |
| `14_tuong_phan_thap` | Cứu Long | Cửu Long | spelling |
| `14_tuong_phan_thap` | thầy | thấy | spelling |

## Sửa chính tả sau OCR – Tesseract 5 (vie_agri, fine-tune) + sửa chính tả AI

ChinhtaAI tự sửa **6** chỗ và đánh dấu **27** chỗ cần xem lại trên 14 ảnh. Các chỗ đã tự sửa (chữ OCR đọc → chữ đã sửa):

| Ảnh | OCR đọc | Đã sửa thành |
|---|---|---|
| `03_tahoma_nho` | góc phõ | góc phố |
| `09_hai_cot` | đầy nhanh | đẩy nhanh |
| `10_a4_day_chu` | via hè | vỉa hè |
| `13_anh_chup_nghieng` | via hè | vỉa hè |
| `13_anh_chup_nghieng` | thoắn | thẳng |
| `13_anh_chup_nghieng` | trêo | trên |

Chỗ chỉ đánh dấu (không sửa):

| Ảnh | Chữ trong văn bản | Gợi ý | Loại |
|---|---|---|---|
| `01_times` | Ủy ban nhân | Ủy ban nhân dân | uncertain |
| `02_arial` | da giày | da dày | uncertain |
| `03_tahoma_nho` | gói | gối | spelling |
| `03_tahoma_nho` | nắm | năm | spelling |
| `03_tahoma_nho` | làn | làm | uncertain |
| `03_tahoma_nho` | biếc | bia | uncertain |
| `04_times_nghieng` | trổ bông | trỗ bông | uncertain |
| `09_hai_cot` | dựng | dụng | spelling |
| `09_hai_cot` | da giày | da dày | uncertain |
| `09_hai_cot` | via | vỉa | spelling |
| `09_hai_cot` | quen | quên | spelling |
| `09_hai_cot` | thoăn | chăn | uncertain |
| `09_hai_cot` | nắm xôi | năm khô | uncertain |
| `09_hai_cot` | ngát | ngon | uncertain |
| `09_hai_cot` | làn nước | làng nước | uncertain |
| `09_hai_cot` | biếc | biệt | uncertain |
| `10_a4_day_chu` | da giày | da dày | uncertain |
| `10_a4_day_chu` | thoăn | thoáng | uncertain |
| `10_a4_day_chu` | nắm | năm | spelling |
| `10_a4_day_chu` | ngát | ngon | uncertain |
| `10_a4_day_chu` | làn nước | làng nước | uncertain |
| `10_a4_day_chu` | trổ bông | trỗ bông | uncertain |
| `11_scan_mo_nhieu` | Ủy ban nhân | Ủy ban nhân dân | uncertain |
| `12_phan_giai_thap` | da giày | da dày | uncertain |
| `13_anh_chup_nghieng` | gói | gối | spelling |
| `13_anh_chup_nghieng` | làn nước | làng nước | uncertain |
| `13_anh_chup_nghieng` | rao | rào | spelling |

## Cách đọc và giới hạn

- Ảnh thử do máy vẽ từ phông chữ rồi làm xấu nhân tạo (mờ, nhiễu, nghiêng, nén). Tài liệu scan thật, chữ viết tay, con dấu đè lên chữ **chưa có** trong bộ này.
- Vintern chạy đúng cấu hình mặc định của app: chế độ Nhanh, prompt chép nguyên văn. Tesseract: bố cục Tự động, không nối dòng.
- Cột fine-tune: 12/14 ảnh thử dùng phông Times New Roman hoặc Arial. Model fine-tune bằng ảnh sinh từ hai phông này (như `vie_ft`) sẽ có điểm ở các ảnh đó đẹp hơn thực tế. `03_tahoma_nho` (Tahoma) và `05_courier` (Courier New) là hai ảnh dùng phông khác, cho biết model có bị kém đi ở phông lạ không.
- Văn bản từng model trả về nằm trong `benchmark/results/outputs/` để đối chiếu với đáp án `.txt` trong `benchmark/data/`.
- Thêm tài liệu của bạn: bỏ cặp `ten.png` + `ten.txt` (đáp án gõ tay) vào `benchmark/data/` rồi chạy lại `run_benchmark.py`.
