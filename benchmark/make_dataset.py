"""Tạo bộ ảnh thử OCR tiếng Việt kèm đáp án (ảnh + file .txt cùng tên) vào benchmark/data/.

Chạy:  .venv\\Scripts\\python.exe benchmark\\make_dataset.py
Muốn thử trên tài liệu thật: tự bỏ thêm cặp  ten.png + ten.txt  vào benchmark/data/.
"""
from __future__ import annotations

import io
import json
import random
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

DATA_DIR = Path(__file__).parent / "data"
FONT_DIR = Path("C:/Windows/Fonts")
PAGE_W = 1240  # chiều ngang A4 ở 150 dpi
MARGIN = 90

P_HANH_CHINH = (
    "Căn cứ Luật Tổ chức chính quyền địa phương ngày 19 tháng 6 năm 2015 và Nghị định số 30/2020/NĐ-CP "
    "ngày 05 tháng 3 năm 2020 của Chính phủ về công tác văn thư, Ủy ban nhân dân tỉnh yêu cầu các sở, ban, "
    "ngành và Ủy ban nhân dân các huyện, thị xã, thành phố nghiêm túc thực hiện việc tiếp nhận, xử lý văn bản "
    "điện tử trên hệ thống quản lý văn bản và điều hành. Thủ trưởng các cơ quan, đơn vị chịu trách nhiệm trước "
    "Chủ tịch Ủy ban nhân dân tỉnh về tiến độ, chất lượng giải quyết hồ sơ thuộc thẩm quyền. Trong quá trình "
    "triển khai, nếu có khó khăn, vướng mắc, đề nghị phản ánh kịp thời về Văn phòng Ủy ban nhân dân tỉnh để "
    "tổng hợp, báo cáo và đề xuất hướng xử lý trước ngày 25 hằng tháng."
)
P_KINH_TE = (
    "Theo số liệu của Tổng cục Thống kê, tổng sản phẩm trong nước quý III ước tính tăng 7,4% so với cùng kỳ "
    "năm trước, trong đó khu vực công nghiệp và xây dựng đóng góp nhiều nhất vào mức tăng chung. Kim ngạch "
    "xuất khẩu hàng hóa đạt 108,6 tỷ USD, tăng 15,8%; nhập khẩu đạt 99,7 tỷ USD, tăng 17,2%. Nhiều doanh "
    "nghiệp dệt may, da giày và điện tử cho biết đơn hàng đã phục hồi rõ rệt, song chi phí vận chuyển và giá "
    "nguyên liệu vẫn ở mức cao. Các chuyên gia khuyến nghị tiếp tục giữ ổn định kinh tế vĩ mô, kiểm soát lạm "
    "phát dưới 4% và đẩy nhanh giải ngân vốn đầu tư công trong những tháng cuối năm."
)
P_VAN_HOC = (
    "Buổi sớm mùa thu, sương còn giăng mỏng trên mặt hồ, những chiếc lá bàng đỏ thẫm khẽ rơi xuống vỉa hè "
    "lát gạch. Bà cụ bán xôi ngồi ở góc phố quen thuộc, đôi tay thoăn thoắt gói từng nắm xôi nóng hổi vào lá "
    "sen thơm ngát. Lũ trẻ ríu rít gọi nhau đến trường, tiếng cười trong trẻo hòa cùng tiếng chuông xe đạp "
    "leng keng. Xa xa, ngọn tháp cổ kính ẩn hiện sau rặng liễu rủ, lặng lẽ soi bóng xuống làn nước xanh biếc. "
    "Tôi chợt nhớ những ngày thơ ấu được mẹ dắt đi qua con đường này, ngửi thấy mùi hoa sữa nồng nàn và nghe "
    "tiếng rao khuya vọng lại từ ngõ nhỏ."
)
P_KHOA_HOC = (
    "Nghiên cứu khảo sát ảnh hưởng của nhiệt độ và độ ẩm đến quá trình sinh trưởng của giống lúa chịu mặn tại "
    "vùng đồng bằng sông Cửu Long. Kết quả cho thấy khi độ mặn vượt ngưỡng 4 phần nghìn, năng suất giảm trung "
    "bình 18,5% so với ruộng đối chứng, đặc biệt ở giai đoạn trổ bông. Nhóm tác giả đề xuất điều chỉnh lịch "
    "gieo sạ, tăng cường bón phân hữu cơ và sử dụng chế phẩm vi sinh nhằm cải thiện khả năng giữ nước của đất. "
    "Những khuyến nghị này cần được kiểm chứng thêm qua các vụ mùa kế tiếp trước khi nhân rộng ra toàn khu vực."
)
L_BIEU_MAU = [
    "Họ và tên: Nguyễn Thị Thanh Hương",
    "Ngày sinh: 23/08/1994",
    "Giới tính: Nữ",
    "Số căn cước công dân: 048194006721",
    "Địa chỉ thường trú: Số 127 đường Nguyễn Văn Linh, phường Nam Dương, quận Hải Châu, thành phố Đà Nẵng",
    "Số điện thoại: 0905 123 456",
    "Thư điện tử: huong.nguyen@example.com",
    "Mã số thuế: 0401234567",
    "Số tài khoản: 0071000123456 tại Ngân hàng Á Châu, chi nhánh Đà Nẵng",
    "Số tiền: 12.750.000 đồng (Mười hai triệu bảy trăm năm mươi nghìn đồng)",
    "Hợp đồng số: 45/2026/HĐLĐ-KT ký ngày 02/01/2026",
]
L_IN_HOA = [
    "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
    "BIÊN BẢN BÀN GIAO TÀI SẢN",
    "HÔM NAY, NGÀY 12 THÁNG 10 NĂM 2026, TẠI TRỤ SỞ CÔNG TY CỔ PHẦN XÂY DỰNG PHƯƠNG ĐÔNG, CHÚNG TÔI GỒM:",
    "BÊN GIAO: ÔNG TRẦN QUỐC KHÁNH, TRƯỞNG PHÒNG HÀNH CHÍNH",
    "BÊN NHẬN: BÀ LÊ THỊ MỸ DUYÊN, KẾ TOÁN TRƯỞNG",
    "HAI BÊN THỐNG NHẤT BÀN GIAO CÁC TÀI SẢN, THIẾT BỊ VĂN PHÒNG THEO DANH MỤC ĐÍNH KÈM. BIÊN BẢN ĐƯỢC LẬP "
    "THÀNH HAI BẢN, MỖI BÊN GIỮ MỘT BẢN CÓ GIÁ TRỊ PHÁP LÝ NHƯ NHAU.",
]
TABLE = [
    ["STT", "Họ và tên", "Chức vụ", "Phòng ban", "Lương cơ bản"],
    ["1", "Phạm Đức Thắng", "Giám đốc", "Ban điều hành", "45.000.000"],
    ["2", "Đỗ Thị Quỳnh Như", "Kế toán trưởng", "Tài chính", "28.500.000"],
    ["3", "Huỳnh Tấn Phát", "Kỹ sư phần mềm", "Công nghệ", "22.000.000"],
    ["4", "Vũ Ngọc Ánh", "Chuyên viên nhân sự", "Hành chính", "16.800.000"],
    ["5", "Bùi Văn Nghĩa", "Lái xe", "Hậu cần", "11.200.000"],
]


def font(name: str, size: int) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype(str(FONT_DIR / name), size)


def wrap(draw: ImageDraw.ImageDraw, text: str, fnt, max_w: int) -> list[str]:
    lines, cur = [], ""
    for word in text.split():
        trial = (cur + " " + word).strip()
        if draw.textlength(trial, font=fnt) <= max_w or not cur:
            cur = trial
        else:
            lines.append(cur)
            cur = word
    if cur:
        lines.append(cur)
    return lines


def render(paragraphs: list[str], fnt, line_gap=1.45, para_gap=0.6, width=PAGE_W, margin=MARGIN,
           fg="black", bg="white", min_height=0) -> Image.Image:
    """Vẽ các đoạn văn (tự xuống dòng) lên nền trắng, cao vừa đủ nội dung."""
    probe = ImageDraw.Draw(Image.new("RGB", (10, 10)))
    size = fnt.size
    rows: list[tuple[str, bool]] = []
    for p in paragraphs:
        for i, line in enumerate(wrap(probe, p, fnt, width - 2 * margin)):
            rows.append((line, i == 0))
    height = margin
    for _, first in rows:
        height += int(size * line_gap) + (int(size * para_gap) if first else 0)
    height = max(height + margin, min_height)
    img = Image.new("RGB", (width, height), bg)
    d = ImageDraw.Draw(img)
    y = margin
    for line, first in rows:
        if first:
            y += int(size * para_gap)
        d.text((margin, y), line, font=fnt, fill=fg)
        y += int(size * line_gap)
    return img


def render_table(rows: list[list[str]]) -> Image.Image:
    xs = [90, 170, 480, 760, 980, 1150]
    row_h, y0 = 62, 150
    img = Image.new("RGB", (PAGE_W, y0 + row_h * len(rows) + 110), "white")
    d = ImageDraw.Draw(img)
    d.text((360, 60), "DANH SÁCH CÁN BỘ, NHÂN VIÊN", font=font("timesbd.ttf", 32), fill="black")
    for r, row in enumerate(rows):
        f = font("timesbd.ttf", 25) if r == 0 else font("times.ttf", 25)
        for c, cell in enumerate(row):
            d.text((xs[c] + 12, y0 + r * row_h + 17), cell, font=f, fill="black")
    for r in range(len(rows) + 1):
        d.line((xs[0], y0 + r * row_h, xs[-1], y0 + r * row_h), fill="black", width=2)
    for x in xs:
        d.line((x, y0, x, y0 + row_h * len(rows)), fill="black", width=2)
    return img


def render_two_columns(left: str, right: str, fnt) -> Image.Image:
    col_w = (PAGE_W - 2 * MARGIN - 70) // 2
    a = render([left], fnt, width=col_w + 2 * 10, margin=10)
    b = render([right], fnt, width=col_w + 2 * 10, margin=10)
    img = Image.new("RGB", (PAGE_W, max(a.height, b.height) + 2 * MARGIN), "white")
    img.paste(a, (MARGIN - 10, MARGIN))
    img.paste(b, (MARGIN + col_w + 70 - 10, MARGIN))
    return img


# ---- các kiểu làm xấu ảnh, mô phỏng scan / chụp ----
def add_noise(img: Image.Image, sigma: float, rng) -> Image.Image:
    arr = np.asarray(img).astype(np.float32)
    arr += rng.normal(0, sigma, arr.shape)
    return Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8))


def jpeg(img: Image.Image, quality: int) -> Image.Image:
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=quality)
    buf.seek(0)
    return Image.open(buf).convert("RGB")


def lighting(img: Image.Image, lo=0.62, hi=1.0) -> Image.Image:
    """Ánh sáng không đều: tối dần về góc dưới bên phải."""
    w, h = img.size
    gx = np.linspace(hi, (hi + lo) / 2, w)[None, :]
    gy = np.linspace(hi, lo + 0.15, h)[:, None]
    arr = np.asarray(img).astype(np.float32) * (gx * gy)[:, :, None]
    return Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8))


def build() -> list[dict]:
    rng = np.random.default_rng(2026)
    random.seed(2026)
    times28, arial26 = font("times.ttf", 28), font("arial.ttf", 26)
    cases: list[dict] = []

    def add(name, desc, img, truth, ext="png", group="Ảnh sạch"):
        cases.append({"name": name, "desc": desc, "group": group, "file": f"{name}.{ext}"})
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        if ext == "jpg":
            img.save(DATA_DIR / f"{name}.jpg", quality=92)
        else:
            img.save(DATA_DIR / f"{name}.png")
        (DATA_DIR / f"{name}.txt").write_text(truth, encoding="utf-8")

    # --- Ảnh sạch, nhiều phông chữ ---
    add("01_times", "Times New Roman 13,5pt, văn bản hành chính", render([P_HANH_CHINH], times28), P_HANH_CHINH)
    add("02_arial", "Arial 12,5pt, tin kinh tế nhiều con số", render([P_KINH_TE], arial26), P_KINH_TE)
    add("03_tahoma_nho", "Tahoma 8,5pt (chữ nhỏ), văn miêu tả", render([P_VAN_HOC], font("tahoma.ttf", 18)), P_VAN_HOC)
    add("04_times_nghieng", "Times New Roman nghiêng 13,5pt", render([P_KHOA_HOC], font("timesi.ttf", 28)), P_KHOA_HOC)
    add("05_courier", "Courier New 11,5pt (đều nét như máy chữ)", render([P_HANH_CHINH], font("cour.ttf", 24)), P_HANH_CHINH)
    add("06_in_hoa", "CHỮ IN HOA đậm có dấu", render(L_IN_HOA, font("timesbd.ttf", 27)), "\n".join(L_IN_HOA))
    add("07_bieu_mau", "Biểu mẫu: họ tên, địa chỉ, số, mã, tiền", render(L_BIEU_MAU, arial26, para_gap=0.35), "\n".join(L_BIEU_MAU), group="Bố cục")
    table_truth = "DANH SÁCH CÁN BỘ, NHÂN VIÊN\n" + "\n".join(" ".join(r) for r in TABLE)
    add("08_bang", "Bảng 6 hàng x 5 cột có kẻ khung", render_table(TABLE), table_truth, group="Bố cục")
    add("09_hai_cot", "Hai cột chữ cạnh nhau (đọc hết cột trái rồi cột phải)",
        render_two_columns(P_KINH_TE, P_VAN_HOC, font("times.ttf", 23)), P_KINH_TE + "\n" + P_VAN_HOC, group="Bố cục")
    a4 = [P_HANH_CHINH, P_KINH_TE, P_VAN_HOC, P_KHOA_HOC]
    add("10_a4_day_chu", "Trang A4 kín chữ (4 đoạn, ~470 từ), Times 11,5pt",
        render(a4, font("times.ttf", 24), min_height=1754), "\n".join(a4), group="Bố cục")

    # --- Ảnh xấu: cùng nội dung với ảnh sạch để thấy mức sụt giảm ---
    scan = render([P_HANH_CHINH], times28).rotate(1.2, expand=True, fillcolor="white", resample=Image.BICUBIC)
    scan = jpeg(add_noise(scan.filter(ImageFilter.GaussianBlur(1.0)), 14, rng), 45)
    add("11_scan_mo_nhieu", "Như 01 nhưng mờ + nhiễu hạt + lệch 1,2° + JPEG nén mạnh", scan, P_HANH_CHINH, "jpg", "Ảnh xấu")

    low = render([P_KINH_TE], arial26)
    low = low.resize((int(low.width * 0.55), int(low.height * 0.55)), Image.LANCZOS)
    add("12_phan_giai_thap", "Như 02 nhưng thu nhỏ còn 55% (khoảng 80 dpi)", low, P_KINH_TE, group="Ảnh xấu")

    photo = render([P_VAN_HOC], times28).rotate(4, expand=True, fillcolor="white", resample=Image.BICUBIC)
    photo = jpeg(lighting(photo.filter(ImageFilter.GaussianBlur(0.7))), 60)
    add("13_anh_chup_nghieng", "Chụp bằng điện thoại: nghiêng 4°, ánh sáng không đều, hơi mờ", photo, P_VAN_HOC, "jpg", "Ảnh xấu")

    faded = add_noise(render([P_KHOA_HOC], times28, fg="#7a7a7a", bg="#d9d9d9"), 6, rng)
    add("14_tuong_phan_thap", "Chữ xám nhạt trên nền xám (bản photo mờ)", faded, P_KHOA_HOC, group="Ảnh xấu")

    (DATA_DIR / "cases.json").write_text(json.dumps(cases, ensure_ascii=False, indent=2), encoding="utf-8")
    return cases


if __name__ == "__main__":
    for c in build():
        print(c["file"])
