"""Kiểu văn bản (thể thức) cho bước xuất Word căn chỉnh – bản Python của OcrCore/KieuVanBan.cs.

kieu_van_ban/kieu_co_san.json: các kiểu có sẵn theo VBTM (Nghị định 30, văn bản Đảng, Đoàn, Công đoàn, Công an,
Quân đội) và danh sách thông số («truong») mà giao diện dùng để dựng ô sửa. Kiểu người dùng tự tạo (vd theo
thực tế Agribank) và kiểu dự phòng lưu ở kieu_van_ban/kieu_tu_tao.json, cùng định dạng.

Chế độ «tự nhận biết»: so từ khóa «nhan_biet» của từng kiểu với phần đầu văn bản (quốc hiệu/tiêu đề, tên cơ
quan, số) đã bỏ dấu. Nhiều kiểu cùng khớp thì kiểu có từ khoá khớp DÀI hơn (cụ thể hơn) thắng – «CÔNG ĐOÀN
AGRIBANK» theo kiểu Công đoàn chứ không theo kiểu tự tạo có từ khoá «AGRIBANK»; bằng nhau thì kiểu tự tạo thắng.
Không khớp kiểu nào thì dùng kiểu dự phòng.
"""
from __future__ import annotations

import copy
import json
import os
import re
import threading
import unicodedata
import uuid
from pathlib import Path
from typing import Callable, Optional

DIR = Path(os.environ.get("KIEU_VAN_BAN_DIR") or Path(__file__).parent / "kieu_van_ban")
TU_DONG = "tu_dong"
MAC_DINH = "nd30"
_lock = threading.Lock()


def norm(text: str) -> str:
    text = unicodedata.normalize("NFD", text or "")
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    text = text.replace("đ", "d").replace("Đ", "D").upper()
    return " ".join(re.sub(r"[^A-Z0-9]+", " ", text).split())


def _read(path: Path) -> dict:
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        return {}


def _builtin_file() -> dict:
    return _read(DIR / "kieu_co_san.json")


def schema() -> list[dict]:
    return _builtin_file().get("truong", [])


def builtin() -> list[dict]:
    out = []
    for k in _builtin_file().get("kieu", []):
        k = dict(k)
        k["co_san"] = True
        out.append(k)
    return out


def _user() -> dict:
    data = _read(DIR / "kieu_tu_tao.json")
    data.setdefault("du_phong", MAC_DINH)
    data["kieu"] = [k for k in data.get("kieu", []) if isinstance(k, dict) and k.get("id")]
    for k in data["kieu"]:
        k["co_san"] = False
    return data


def _base() -> dict:
    """Giá trị của kiểu Nghị định 30 – nền cho thông số thiếu trong kiểu tự tạo."""
    return next((k for k in builtin() if k["id"] == MAC_DINH), {})


def sanitize(kind: dict) -> dict:
    """Giữ thông số đúng kiểu dữ liệu, trong khoảng cho phép; thiếu thì lấy theo Nghị định 30."""
    base = _base()
    out = {"id": str(kind.get("id") or ""), "co_san": bool(kind.get("co_san"))}
    for f in schema():
        key, kind_ = f["ma"], f["loai"]
        v = kind.get(key, base.get(key))
        if kind_ == "so":
            try:
                v = float(v)
            except (TypeError, ValueError):
                v = float(base.get(key, f.get("min", 0)))
            v = min(max(v, f.get("min", v)), f.get("max", v))
            v = int(v) if v == int(v) else round(v, 2)
        elif kind_ == "bat":
            v = bool(v)
        elif kind_ == "chon":
            allowed = [c[0] for c in f.get("chon", [])]
            v = v if v in allowed else base.get(key, allowed[0] if allowed else "")
        elif kind_ == "ds":
            if isinstance(v, str):
                v = v.split(",")
            v = [norm(x) for x in (v or []) if norm(x)][:30]
        else:
            v = str(v if v is not None else "").strip()[:200]
        out[key] = v
    if not out.get("ten"):
        out["ten"] = "Kiểu chưa đặt tên"
    if not out.get("phong_chu"):
        out["phong_chu"] = "Times New Roman"
    return out


def all_kinds() -> list[dict]:
    """Kiểu có sẵn rồi kiểu tự tạo (thứ tự hiển thị)."""
    with _lock:
        return [sanitize(k) for k in builtin()] + [sanitize(k) for k in _user()["kieu"]]


def info() -> dict:
    with _lock:
        user = _user()
        return {"truong": schema(), "kieu": [sanitize(k) for k in builtin()] + [sanitize(k) for k in user["kieu"]],
                "du_phong": user["du_phong"], "tu_dong": TU_DONG}


def get(kind_id: str) -> dict:
    kinds = all_kinds()
    return next((k for k in kinds if k["id"] == kind_id), None) or next(k for k in kinds if k["id"] == MAC_DINH)


def fallback() -> dict:
    with _lock:
        fid = _user()["du_phong"]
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


def _write(user: dict) -> None:
    DIR.mkdir(parents=True, exist_ok=True)
    data = {"ghi_chu": "Kiểu văn bản tự tạo (sửa trong ứng dụng OCR). du_phong: kiểu dùng khi tự nhận biết không ra.",
            "du_phong": user["du_phong"],
            "kieu": [{k: v for k, v in sanitize(x).items() if k != "co_san"} for x in user["kieu"]]}
    tmp = DIR / "kieu_tu_tao.json.tmp"
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, DIR / "kieu_tu_tao.json")


def edit(req: dict) -> dict:
    """Thao tác từ giao diện: {"luu": {...}} tạo/sửa kiểu tự tạo, {"xoa": id}, {"du_phong": id}.
    Trả lại info() (thêm "id" của kiểu vừa lưu)."""
    saved = None
    with _lock:
        user = _user()
        ids = {k["id"] for k in builtin()}
        if "luu" in req:
            if not isinstance(req["luu"], dict):
                raise ValueError("«luu» phải là một kiểu văn bản (đối tượng JSON).")
            kind = dict(req["luu"])
            kid = str(kind.get("id") or "")
            if not kid or kid in ids or not re.fullmatch(r"[a-z0-9_]{1,40}", kid):
                kid = "tu_tao_" + uuid.uuid4().hex[:8]
            kind["id"], kind["co_san"] = kid, False
            kind = sanitize(kind)
            if any(k["id"] == kid for k in user["kieu"]):
                user["kieu"] = [kind if k["id"] == kid else k for k in user["kieu"]]
            else:
                user["kieu"].append(kind)
            saved = kid
        if "xoa" in req:
            kid = str(req["xoa"])
            user["kieu"] = [k for k in user["kieu"] if k["id"] != kid]
            if user["du_phong"] == kid:
                user["du_phong"] = MAC_DINH
        if "du_phong" in req:
            kid = str(req["du_phong"])
            if kid in ids or any(k["id"] == kid for k in user["kieu"]):
                user["du_phong"] = kid
        _write(user)
    out = info()
    if saved:
        out["id"] = saved
    return out


def copy_of(kind: dict) -> dict:
    k = copy.deepcopy(kind)
    k["id"], k["co_san"] = "", False
    k["ten"] = (kind.get("ten") or "") + " (bản sao)"
    return k
