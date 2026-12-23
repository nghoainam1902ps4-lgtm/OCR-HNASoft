"""Kiểu văn bản (quy chuẩn thể thức) cho bước xuất Word căn chỉnh – bản Python của OcrCore/KieuVanBan.cs.

Ba bản OCR Python, OCR .NET và add-in Word «HNA Văn bản» dùng CHUNG:
  - kieu_van_ban/kieu_co_san.json: định nghĩa thông số («truong»), bố cục màn hình cài đặt («bo_cuc»), giới hạn hợp
    chuẩn («chuan») và các quy chuẩn có sẵn («kieu»: Agribank, Nghị định 30, Đảng, Công an, Quân đội, Đoàn, Công đoàn);
  - %APPDATA%/HnaVB/kieu_van_ban/kieu_tu_tao.json: quy chuẩn người dùng tự tạo, quy chuẩn có sẵn đã chỉnh sửa và
    quy chuẩn dự phòng. Sửa ở bản nào thì hai bản kia thấy ngay. Biến KIEU_VAN_BAN_DIR: để cả hai tệp ở thư mục đó.
Sửa cách đọc / kiểm tra ở đây thì sửa cả KieuVanBan.cs và static/kieu.js, rồi chạy kiem_tra_dong_bo.py.

Chế độ «tự nhận biết»: so từ khóa «nhan_biet» của từng kiểu với phần đầu văn bản (quốc hiệu/tiêu đề, tên cơ
quan, số) đã bỏ dấu. Nhiều kiểu cùng khớp thì kiểu có từ khoá khớp DÀI hơn (cụ thể hơn) thắng – «CÔNG ĐOÀN
AGRIBANK» theo kiểu Công đoàn chứ không theo kiểu tự tạo có từ khoá «AGRIBANK»; bằng nhau thì kiểu tự tạo thắng.
Không khớp kiểu nào thì dùng kiểu dự phòng.
"""
from __future__ import annotations

import json
import os
import re
import threading
import time
import unicodedata
import uuid
from pathlib import Path
from typing import Callable, Optional

DIR = Path(os.environ.get("KIEU_VAN_BAN_DIR") or Path(__file__).parent / "kieu_van_ban")
USER_FILE = "kieu_tu_tao.json"
TU_DONG = "tu_dong"
MAC_DINH = "nd30"             # nền cho thông số thiếu
DU_PHONG = "agribank"         # văn bản không nhận biết được thì dùng (người dùng đổi được)
SUA_CHUA = 1                  # mức sửa chữa dữ liệu cũ đã ghi vào tệp (sua_chua): mỗi mức chỉ làm một lần
_lock = threading.Lock()


def user_dir() -> Path:
    """Thư mục cấu hình chung của ba bản."""
    appdata = os.environ.get("APPDATA")
    if os.environ.get("KIEU_VAN_BAN_DIR") or not appdata:
        return DIR
    return Path(appdata) / "HnaVB" / "kieu_van_ban"


def norm(text: str) -> str:
    text = unicodedata.normalize("NFD", text or "")
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    text = text.replace("đ", "d").replace("Đ", "D").upper()
    return " ".join(re.sub(r"[^A-Z0-9]+", " ", text).split())


def _retry(action):
    """Tệp dùng chung có thể đang được bản khác đọc / ghi: thử lại vài lần."""
    for i in range(10):
        try:
            return action()
        except PermissionError:
            if i == 9:
                raise
            time.sleep(0.05)


def _read(path: Path, user: bool = False) -> dict:
    """user: tệp của người dùng – hỏng (mất điện lúc đang ghi, sửa tay sai) thì đổi tên để giữ lại và coi như chưa có gì;
    không thì mọi lần xuất Word và cả màn hình cài đặt đều báo lỗi, không tự sửa được."""
    try:
        text = _retry(lambda: path.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        return {}
    if not text.strip():
        return {}
    try:
        data = json.loads(text)
    except ValueError:
        if not user:
            raise
        try:
            path.rename(path.with_name(path.name + time.strftime(".hong-%Y%m%d-%H%M%S")))
        except OSError:
            pass
        return {}
    return data if isinstance(data, dict) else {}


def _builtin_file() -> dict:
    return _read(DIR / "kieu_co_san.json")


def schema() -> list[dict]:
    return _builtin_file().get("truong", [])


# ----------------------------------------------------------------------------
# Đọc, nâng cấp, kiểm tra dữ liệu
# ----------------------------------------------------------------------------
def line_spacing(value) -> Optional[str]:
    """Chuẩn hoá giãn dòng: «Single», «1.15 lines» (theo lần) hoặc «Exactly 20pt»; None nếu không hiểu."""
    if isinstance(value, bool) or value is None:
        return None
    s = str(value).strip()
    if s.lower() == "single":
        return "Single"
    m = re.fullmatch(r"(?:(exactly)\s*)?(\d+(?:[.,]\d+)?)\s*(pt|lines?)?", s, re.I)
    if not m:
        return None
    n = float(m.group(2).replace(",", "."))
    if m.group(1) or (m.group(3) or "").lower() == "pt":
        return f"Exactly {_num_text(min(max(n, 6), 72))}pt"
    n = min(max(n, 0.5), 5)
    return "Single" if abs(n - 1) < 0.005 else f"{_num_text(n)} lines"


def _num_text(n: float) -> str:
    return f"{round(n, 2):g}"


def line_spacing_parts(value: str) -> tuple[float, float]:
    """(giãn dòng theo lần, giãn dòng chính xác pt – 0 là theo lần)."""
    s = line_spacing(value) or "1.15 lines"
    if s == "Single":
        return 1.0, 0.0
    n = float(re.search(r"[\d.]+", s).group())
    return (1.0, n) if s.startswith("Exactly") else (n, 0.0)


def _upgrade(kind: dict) -> dict:
    """Kiểu tự tạo của phiên bản 1.0 (40 thông số) -> bộ thông số chung với add-in."""
    if "dau_co" not in kind or "co_quan_co" in kind:
        return kind
    k = dict(kind)
    k.setdefault("goc", {"*": "dang_hd05", "***": "doan_hd29"}.get(k.get("ngan_cach_co_quan"), MAC_DINH))
    org = k["goc"] in ("dang_hd05", "doan_hd29")
    k["quoc_hieu_co"] = k.get("tieu_de_to_chuc_co", k["dau_co"]) if org else k["dau_co"]
    k["tieu_ngu_co"] = k["co_quan_co"] = k["dau_co"]
    if "ky_co" in k:
        k["quyen_han_co"] = k["ky_co"]
    exact = k.get("gian_dong_pt")
    if isinstance(exact, (int, float)) and exact > 0:
        k["gian_dong"] = f"Exactly {_num_text(exact)}pt"
    if isinstance(k.get("thut_dau_dong"), (int, float)):
        k["thut_dau_dong_cm"] = k["thut_dau_dong"] / 10
    pos = {"dau_giua": ("dau", "giua"), "cuoi_giua": ("cuoi", "giua"), "cuoi_phai": ("cuoi", "phai"), "khong": ("khong", "giua")}
    if k.get("so_trang") in pos:
        k["so_trang_vi_tri"], k["so_trang_can"] = pos[k["so_trang"]]
    if "so_trang_trang_dau" in k:
        k["an_so_trang_dau"] = not k["so_trang_trang_dau"]
    if str(k.get("ngan_cach_trich_yeu", "")).startswith("------"):
        k["ngan_cach_trich_yeu"] = "gach"
    if isinstance(k.get("dong_trong_chu_ky"), (int, float)):
        k["dong_trong_chu_ky"] += 1            # trước đây họ tên còn được cách thêm 12 pt
    return k


def _sanitize(kind: dict, fields: list[dict], builtin: dict[str, dict]) -> dict:
    """Giữ thông số đúng kiểu dữ liệu, trong khoảng cho phép; thiếu thì lấy theo quy chuẩn gốc của kiểu."""
    kind = _upgrade(kind)
    kid = str(kind.get("id") or "")
    goc = kind.get("goc")
    if kid in builtin:
        goc = builtin[kid].get("goc") or kid    # quy chuẩn có sẵn không đổi được gốc (add-in cũ từng ghi nd30 cho Agribank)
    goc = goc if goc in builtin else kid if kid in builtin else MAC_DINH
    base = builtin.get(kid) or builtin.get(goc) or {}
    out = {"id": kid, "co_san": kid in builtin}
    for f in fields:
        key, loai = f["ma"], f["loai"]
        v = kind.get(key, base.get(key))
        if key == "goc":
            v = goc
        elif loai == "so":
            try:
                v = float(v.replace(",", ".") if isinstance(v, str) else v)
                if v != v or v in (float("inf"), float("-inf")):
                    raise ValueError
            except (TypeError, ValueError):
                v = float(base.get(key, f.get("min", 0)))
            v = round(min(max(v, f.get("min", v)), f.get("max", v)), 0 if f.get("nguyen") else 2)
            v = int(v) if v == int(v) else v
        elif loai == "bat":
            v = v is True
        elif loai == "chon":
            allowed = [c[0] for c in f.get("chon", [])]
            v = v if v in allowed else base.get(key, allowed[0] if allowed else "")
        elif loai == "gian":
            v = line_spacing(v) or line_spacing(base.get(key)) or "1.15 lines"
        elif loai == "ds":
            if isinstance(v, str):
                v = v.split(",")
            v = [norm(str(x)) for x in (v or []) if norm(str(x))][:30]
        else:
            v = str(v if v is not None else "").strip()[:200]
        out[key] = v
    out["ten"] = out.get("ten") or "Quy chuẩn chưa đặt tên"
    out["phong_chu"] = out.get("phong_chu") or "Times New Roman"
    out["noi_nhan_tieu_de_chu"] = out.get("noi_nhan_tieu_de_chu") or "Nơi nhận:"
    out["noi_nhan_dau_dong"] = out.get("noi_nhan_dau_dong") or "-"
    return out


def _du_phong(data: dict) -> str:
    """Quy chuẩn dự phòng trong tệp; tệp trước khi có quy chuẩn Agribank ghi sẵn nd30 (không phải người dùng chọn)."""
    v = str(data.get("du_phong") or DU_PHONG)
    return DU_PHONG if v == MAC_DINH and (data.get("phien_ban") or 0) < 3 else v


UNIT = re.compile(r"(CHI NHANH|PHONG GIAO DICH|PGD|VAN PHONG|TRUNG TAM|SO GIAO DICH|TRUONG)\b")     # đầu tên đơn vị thuộc cơ quan cấp trên


def _split_unit(line: str, last: str) -> list[str]:
    """«VIỆT NAM – CHI NHÁNH SỐ MỘT» -> «VIỆT NAM», «CHI NHÁNH SỐ MỘT» (last: từ cuối của tên cơ quan cấp trên, vd NAM)."""
    words = [(m.start(), m.end(), norm(m[0])) for m in re.finditer(r"[^\s–—-]+", line)]
    for a, b in zip(words, words[1:]):
        if a[2] == last and UNIT.match(norm(line[b[0]:])):
            return [line[:a[1]].strip(), line[b[0]:].strip()]
    return [line]


def break_agency(lines: list[str], config: str) -> tuple[list[str], int]:
    """Tên cơ quan cấp trên viết thành các dòng theo cấu hình («dòng 1 | dòng 2»), dù văn bản ngắt dòng khác hay OCR sai vài
    chữ: (các dòng mới, số dòng thuộc cơ quan cấp trên – 0 nếu văn bản không có tên đó). Tên đơn vị viết liền sau tên cơ quan
    cấp trên («… VIỆT NAM – CHI NHÁNH …») được đưa xuống dòng riêng. Văn bản của phòng giao dịch: mọi dòng trước tên phòng là
    đơn vị quản lý trực tiếp, kể cả chi nhánh."""
    want_lines = [x.strip() for x in (config or "").split("|") if x.strip()]
    want = norm(" ".join(want_lines)).split()
    if not want:
        return lines, 0
    parts = [x for line in lines for x in _split_unit(line, want[-1])]
    best, upto = 0.0, 0
    for m in range(1, min(len(parts), 4) + 1):
        have, left = norm(" ".join(parts[:m])).split(), list(want)
        common = 0
        for w in have:
            if w in left:
                left.remove(w)
                common += 1
        score = 2 * common / (len(have) + len(want))
        if score > best + 1e-9:
            best, upto = score, m
    if best < 0.85:
        return lines, 0
    out, upper = want_lines + parts[upto:], len(want_lines)
    return out, next((i for i in range(upper, len(out)) if re.match(r"(PHONG GIAO DICH|PGD)\b", norm(out[i]))), upper)


class _Store:
    """Nội dung hai tệp tại một thời điểm."""

    def __init__(self):
        f = _builtin_file()
        self.fields = f.get("truong", [])
        raw = [k for k in f.get("kieu", []) if isinstance(k, dict) and k.get("id")]
        self.builtin = {k["id"]: k for k in raw}
        path = user_dir() / USER_FILE
        existed = path.exists()
        data = _read(path, user=True)
        self.saved = {k["id"]: k for k in data.get("kieu", []) if isinstance(k, dict) and k.get("id")}
        self.du_phong = _du_phong(data)
        self.da_nhap = [str(x) for x in data.get("da_nhap", [])]
        # add-in đến bản 1.1.3 chuyển quy chuẩn có sẵn từ cấu hình cũ mà để trống tên cơ quan cấp trên (tên Agribank không
        # còn ngắt thành hai dòng) và từ khoá nhận biết (tự nhận diện không còn nhận ra văn bản Công an, Công đoàn...): lấy
        # lại giá trị của quy chuẩn có sẵn. Lần ghi kế tiếp lưu kết quả kèm sua_chua, từ đó không sửa nữa (mỗi mức một lần,
        # sau đó người dùng sửa sao giữ vậy).
        if not isinstance(data.get("sua_chua"), (int, float)) or data["sua_chua"] < SUA_CHUA:
            for kid in self.da_nhap:
                k, b = self.saved.get(kid), self.builtin.get(kid)
                if k is None or b is None:
                    continue
                if not str(k.get("co_quan_tren_chu") or "").strip() and str(b.get("co_quan_tren_chu") or "").strip():
                    k["co_quan_tren_chu"] = b["co_quan_tren_chu"]
                if not k.get("nhan_biet") and b.get("nhan_biet"):
                    k["nhan_biet"] = list(b["nhan_biet"])
        # kiểu tự tạo của phiên bản cũ nằm trong thư mục app: chuyển một lần sang tệp chung
        if user_dir() != DIR and (DIR / USER_FILE).exists():
            old = _read(DIR / USER_FILE, user=True)
            new = [k for k in old.get("kieu", []) if isinstance(k, dict) and k.get("id")
                   and k["id"] not in self.da_nhap and k["id"] not in self.saved]
            if new:
                for k in new:
                    self.saved[k["id"]] = k
                    self.da_nhap.append(k["id"])
                if not existed:
                    self.du_phong = _du_phong(old)
                try:
                    self.write()
                except OSError:
                    pass

    def clean(self, kind: dict) -> dict:
        return _sanitize(kind, self.fields, self.builtin)

    def kinds(self) -> list[dict]:
        """Quy chuẩn có sẵn (kèm chỉnh sửa của người dùng: da_sua) rồi quy chuẩn tự tạo."""
        out = []
        for kid, k in self.builtin.items():
            std = self.clean(k)
            cur = self.clean(self.saved[kid]) if kid in self.saved else std
            out.append(dict(cur, da_sua=cur != std))
        return out + [dict(self.clean(k), da_sua=False) for kid, k in self.saved.items() if kid not in self.builtin]

    def fallback_id(self) -> str:
        return self.du_phong if self.du_phong in self.builtin or self.du_phong in self.saved else DU_PHONG

    def write(self) -> None:
        folder = user_dir()
        folder.mkdir(parents=True, exist_ok=True)
        kinds = []
        for kid, k in self.saved.items():
            v = self.clean(k)
            if kid in self.builtin and v == self.clean(self.builtin[kid]):
                continue                                # giống quy chuẩn gốc: khỏi lưu
            v.pop("co_san")
            kinds.append(v)
        data = {"ghi_chu": "Quy chuẩn thể thức tự tạo / đã chỉnh sửa, dùng chung cho OCR Python, OCR .NET và add-in Word HNA Văn bản.",
                "phien_ban": 3, "du_phong": self.fallback_id(), "da_nhap": self.da_nhap, "sua_chua": SUA_CHUA,
                "kieu": kinds}
        tmp = folder / f"{USER_FILE}.{uuid.uuid4().hex[:8]}.tmp"
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
        try:
            _retry(lambda: os.replace(tmp, folder / USER_FILE))
        finally:
            tmp.unlink(missing_ok=True)


# ----------------------------------------------------------------------------
# Dùng cho xuất Word và giao diện
# ----------------------------------------------------------------------------
def sanitize(kind: dict) -> dict:
    with _lock:
        return _Store().clean(kind)


def all_kinds() -> list[dict]:
    with _lock:
        return _Store().kinds()


def info() -> dict:
    """Mọi thứ màn hình cài đặt cần. goc = giá trị chuẩn của từng quy chuẩn có sẵn."""
    with _lock:
        st = _Store()
        f = _builtin_file()
        return {"truong": st.fields, "bo_cuc": f.get("bo_cuc", []), "chuan": f.get("chuan", {}), "kieu": st.kinds(),
                "goc": [st.clean(k) for k in st.builtin.values()], "du_phong": st.fallback_id(), "tu_dong": TU_DONG}


def get(kind_id: str) -> dict:
    kinds = all_kinds()
    return next((k for k in kinds if k["id"] == kind_id), None) or next(k for k in kinds if k["id"] == MAC_DINH)


def fallback() -> dict:
    with _lock:
        fid = _Store().fallback_id()
    return get(fid)


def detect(header_text: str) -> dict:
    """Kiểu hợp với phần đầu văn bản: từ khoá khớp dài nhất thắng (bằng nhau: kiểu tự tạo trước); không khớp thì
    kiểu dự phòng."""
    text = f" {norm(header_text)} "
    kinds = all_kinds()
    best, best_len = None, 0
    for k in [k for k in kinds if not k["co_san"]] + [k for k in kinds if k["co_san"]]:
        n = max((len(w) for w in k.get("nhan_biet", []) if w and f" {w} " in text), default=0)
        if n > best_len:
            best, best_len = k, n
    return best or fallback()


def resolver(kieu) -> Callable[[Optional[str]], dict]:
    """Hàm (chữ phần đầu văn bản hoặc None) -> thông số kiểu, theo lựa chọn kieu: id, «tu_dong» hay dict."""
    if isinstance(kieu, dict):
        fixed = sanitize(kieu)
        return lambda _h: fixed
    if not kieu or kieu == TU_DONG:
        return lambda h: detect(h) if h else fallback()
    fixed = get(kieu)
    return lambda _h: fixed


def edit(req: dict) -> dict:
    """Thao tác từ giao diện: {"luu": {...} hoặc [{...}, ...]} thêm/sửa (id rỗng: kiểu mới; id của quy chuẩn có sẵn: lưu
    bản chỉnh sửa), {"xoa": id hoặc [id, ...]} (quy chuẩn có sẵn: trả về giá trị chuẩn), {"du_phong": id}.
    Chỉ ghi những kiểu được gửi lên, không đụng kiểu mà bản khác vừa sửa. Trả lại info() (thêm "id" vừa lưu cuối)."""
    saved = None
    with _lock:
        st = _Store()
        if "luu" in req:
            items = req["luu"] if isinstance(req["luu"], list) else [req["luu"]]
            if not all(isinstance(k, dict) for k in items):
                raise ValueError("«luu» phải là một quy chuẩn (đối tượng JSON) hoặc danh sách quy chuẩn.")
            for k in items:
                kid = str(k.get("id") or "")
                if not re.fullmatch(r"[a-z0-9_]{1,40}", kid):
                    kid = "tu_tao_" + uuid.uuid4().hex[:8]
                st.saved[kid] = st.clean(dict(k, id=kid))
                saved = kid
        if "xoa" in req:
            for kid in req["xoa"] if isinstance(req["xoa"], list) else [req["xoa"]]:
                st.saved.pop(str(kid), None)
        if "du_phong" in req:
            kid = str(req["du_phong"])
            if kid in st.builtin or kid in st.saved:
                st.du_phong = kid
        st.write()
    out = info()
    if saved:
        out["id"] = saved
    return out
