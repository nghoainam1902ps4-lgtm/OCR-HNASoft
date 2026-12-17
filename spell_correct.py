"""Sửa chính tả sau OCR bằng ChinhtaAI (mô hình ProtonX v1.4 + từ điển, lấy từ add-in VBTM).

ChinhtaAI chạy ở tiến trình riêng bằng Python nhúng của chính nó (``worker.py`` qua ``chinhta_worker.py``
– bản vá tốc độ/lỗi lúc chạy; mỗi dòng stdin/stdout là một thông điệp JSON), nên không đụng tới thư viện
của app: Vintern ghim ``transformers`` bản khác, còn bản cài Tesseract không kèm numpy/transformers.
Mỗi trang gửi một lần (các dòng nối lại) để chế độ Ultra chạy mô hình theo lô.

Chính sách sửa (đo trên benchmark – xem README, mục «Sửa chính tả sau OCR»):

- quét chế độ Ultra (mô hình đọc toàn bộ văn bản, không chỉ từ lạ);
- TỰ SỬA chỉ lỗi worker xếp loại ``spelling`` mức ``error``; trừ từ có chữ số, từ IN HOA ngắn
  (tên riêng, chữ viết tắt như LÊ, HĐLĐ) và một từ đơn có trong từ điển bị đổi sang từ khác
  (gói→gối, rao→rào: mô hình hay đổi nhầm ở văn miêu tả) – các chỗ đó chỉ đánh dấu;
- lỗi ``uncertain`` (nghi ngờ) và lặp từ: KHÔNG sửa, chỉ đánh dấu để người dùng xem;
- đổi kiểu đặt dấu thanh (hoà/hòa, hoạ/họa): bỏ qua, vì OCR phải giữ đúng như bản gốc;
- tên riêng (từ Viết Hoa đứng cạnh từ Viết Hoa khác): KHÔNG tự sửa, chỉ đánh dấu –
  mô hình hay đổi tên người sang tên khác (Thy→Thủy), sai tên trong văn bản nhân sự rất nguy hiểm;
- "V/v" bị OCR đọc thành "Vív": sửa thẳng, không qua mô hình;
- thuật ngữ trong ``dictionaries/*.txt`` (vd agribank.txt) mà OCR đã viết đúng: không đổi, không đánh dấu.

Tìm ChinhtaAI theo thứ tự: biến môi trường ``CHINHTA_DIR``, ``tools/ChinhtaAI``, ``models/ChinhtaAI``.
Thư mục đó phải có ``worker.py`` và ``python_embed/python.exe``.
"""
from __future__ import annotations

import atexit
import bisect
import collections
import json
import os
import queue
import re
import subprocess
import threading
import time
import unicodedata
import uuid
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import List, Optional, Tuple

BASE_DIR = Path(__file__).parent
LOAD_TIMEOUT = 300   # giây: lần đầu nạp mô hình + từ điển (máy chậm, ổ cứng HDD)
SCAN_TIMEOUT = 600   # giây cho một lần quét (cả trang)
SCAN_MODE = "ultra"

# Ký tự đánh dấu trong văn bản gửi sang docx_export (vùng Private Use, không xuất hiện trong OCR)
MARK_APPLIED = ("", "")   # đã tự sửa  -> tô xanh lá
MARK_REVIEW = ("", "")    # cần xem lại -> tô vàng
MARK_CHARS = "".join(MARK_APPLIED + MARK_REVIEW)

_VI_LETTERS = re.compile(
    "[àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ]", re.I
)
_WORD = re.compile(r"[^\W\d_]+")


DICT_DIR = BASE_DIR / "dictionaries"


def domain_dictionary_files() -> List[Path]:
    """Các từ điển nghiệp vụ (vd dictionaries/agribank.txt): mỗi dòng một từ/cụm từ, # là chú thích."""
    return sorted(DICT_DIR.glob("*.txt")) if DICT_DIR.is_dir() else []


_protect_re: Optional[Tuple[Optional["re.Pattern"], Optional["re.Pattern"]]] = None


def _protect_patterns():
    """Hai biểu thức tìm mục từ điển nghiệp vụ trong dòng: không phân biệt hoa/thường, và phân biệt
    (chữ viết tắt IN HOA <= 3 chữ cái như TK, PC, GDV – để không khớp nhầm chữ thường "tk", "pc")."""
    global _protect_re
    if _protect_re is None:
        exact, loose = set(), set()
        for f in domain_dictionary_files():
            for line in f.read_text(encoding="utf-8", errors="replace").splitlines():
                t = " ".join(unicodedata.normalize("NFC", line).split())
                if not t or t.startswith("#"):
                    continue
                letters = "".join(_WORD.findall(t))
                (exact if letters.isupper() and len(letters) <= 3 else loose).add(t)

        def build(terms, flags):
            if not terms:
                return None
            alt = "|".join(r"\s+".join(re.escape(w) for w in t.split()) for t in sorted(terms, key=len, reverse=True))
            return re.compile(r"(?<!\w)(?:" + alt + r")(?!\w)", flags)

        _protect_re = (build(exact, 0), build(loose, re.IGNORECASE))
    return _protect_re


def _protected_spans(line: str) -> List[Tuple[int, int]]:
    """Vị trí các mục từ điển nghiệp vụ mà dòng OCR đã viết đúng – không đổi, không đánh dấu."""
    spans: List[Tuple[int, int]] = []
    for rx in _protect_patterns():
        if rx is not None:
            spans += [m.span() for m in rx.finditer(line)]
    return spans


def _touches_protected(original: str, right: str, start: int, protected: List[Tuple[int, int]]) -> bool:
    """Gợi ý có đổi chữ nào nằm trong thuật ngữ được bảo vệ không. So từng từ khi số từ bằng nhau, để
    "chỉ trả"→"chi trả" cạnh thuật ngữ "trả lãi" vẫn sửa được (chỉ "chỉ" đổi, nằm ngoài thuật ngữ)."""
    if not protected:
        return False
    words = list(re.finditer(r"\S+", original))
    repl = right.split()
    if len(words) == len(repl):
        changed = [(start + w.start(), start + w.end()) for w, r in zip(words, repl) if w.group() != r]
    else:
        changed = [(start, start + len(original))]
    return any(s < b and a < e for s, e in changed for a, b in protected)


def find_chinhta() -> Optional[Path]:
    candidates = [
        os.environ.get("CHINHTA_DIR"),
        BASE_DIR / "tools" / "ChinhtaAI",
        BASE_DIR / "models" / "ChinhtaAI",
    ]
    for c in candidates:
        if c and (Path(c) / "worker.py").is_file() and (Path(c) / "python_embed" / "python.exe").is_file():
            return Path(c)
    return None


def availability() -> Tuple[bool, str]:
    """(dùng được hay không, lý do nếu không)."""
    if find_chinhta() is None:
        return False, (
            "Chưa có bộ sửa chính tả ChinhtaAI. Chép thư mục ChinhtaAI (của VBTM) vào tools\\ChinhtaAI "
            "hoặc đặt biến môi trường CHINHTA_DIR trỏ tới thư mục đó."
        )
    return True, ""


# ----------------------------------------------------------------------------
# Tiến trình worker
# ----------------------------------------------------------------------------
class _Worker:
    def __init__(self, root: Path):
        self.root = root
        self.proc: Optional[subprocess.Popen] = None
        self.msgs: "queue.Queue[dict]" = queue.Queue()
        self.stderr_tail: "collections.deque[str]" = collections.deque(maxlen=30)
        self.lock = threading.Lock()

    def alive(self) -> bool:
        return self.proc is not None and self.proc.poll() is None

    def start(self) -> None:
        # PYTHONHASHSEED cố định: ChinhtaAI duyệt từ điển kiểu set, thứ tự đổi theo mỗi tiến trình nên
        # gợi ý cho từ lạ có thể khác nhau giữa các lần chạy; cố định để cùng văn bản luôn sửa giống nhau.
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1", PYTHONHASHSEED="0",
                   CHINHTA_EXTRA_DICTS=os.pathsep.join(str(f) for f in domain_dictionary_files()))
        # chinhta_worker.py: chạy worker.py gốc của ChinhtaAI kèm bản vá tốc độ / lỗi (xem đầu file đó)
        self.proc = subprocess.Popen(
            [str(self.root / "python_embed" / "python.exe"), "-u", str(BASE_DIR / "chinhta_worker.py"),
             str(self.root)],
            cwd=str(self.root),
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            env=env,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        threading.Thread(target=self._read_stdout, daemon=True).start()
        threading.Thread(target=self._read_stderr, daemon=True).start()
        deadline = time.time() + LOAD_TIMEOUT
        while True:
            msg = self._next(deadline, "nạp mô hình")
            kind = msg.get("type")
            if kind == "ready":
                return
            if kind == "error" and msg.get("fatal"):
                self.close()
                raise RuntimeError(f"ChinhtaAI không khởi động được: {msg.get('message')}")

    def _read_stdout(self) -> None:
        assert self.proc and self.proc.stdout
        for raw in self.proc.stdout:
            line = raw.decode("utf-8", "replace").strip().lstrip("﻿")
            if not line:
                continue
            try:
                self.msgs.put(json.loads(line))
            except ValueError:
                self.stderr_tail.append("[stdout không phải JSON] " + line[:200])
        self.msgs.put({"type": "_exit"})

    def _read_stderr(self) -> None:
        assert self.proc and self.proc.stderr
        for raw in self.proc.stderr:
            self.stderr_tail.append(raw.decode("utf-8", "replace").rstrip())

    def _next(self, deadline: float, what: str) -> dict:
        while True:
            left = deadline - time.time()
            if left <= 0:
                self.close()
                raise RuntimeError(f"ChinhtaAI quá thời gian chờ ({what}).")
            try:
                msg = self.msgs.get(timeout=min(left, 1.0))
            except queue.Empty:
                continue
            if msg.get("type") == "_exit":
                tail = " | ".join(list(self.stderr_tail)[-3:])
                raise RuntimeError(f"Tiến trình ChinhtaAI đã thoát ({what}). {tail}".strip())
            return msg

    def scan(self, text: str, mode: str = SCAN_MODE) -> List[dict]:
        with self.lock:
            if not self.alive():
                raise RuntimeError("Tiến trình ChinhtaAI không chạy.")
            rid = uuid.uuid4().hex
            cmd = {"cmd": "scan", "requestId": rid, "snapshotId": rid, "mode": mode, "text": text}
            assert self.proc and self.proc.stdin
            self.proc.stdin.write((json.dumps(cmd, ensure_ascii=False) + "\n").encode("utf-8"))
            self.proc.stdin.flush()
            deadline = time.time() + SCAN_TIMEOUT
            while True:
                msg = self._next(deadline, "quét chính tả")
                if msg.get("requestId") != rid:
                    continue   # progress, hoặc thông điệp cũ
                if msg.get("type") == "result":
                    return msg.get("mistakes") or []
                if msg.get("type") in ("error", "cancelled"):
                    raise WorkerLineError(f"ChinhtaAI báo lỗi: {msg.get('message', msg.get('type'))}")

    def close(self) -> None:
        if self.proc is None:
            return
        try:
            if self.proc.poll() is None and self.proc.stdin:
                self.proc.stdin.write(b'{"cmd": "shutdown"}\n')
                self.proc.stdin.flush()
                self.proc.wait(timeout=5)
        except Exception:  # noqa: BLE001
            pass
        if self.proc.poll() is None:
            self.proc.kill()
        self.proc = None


_worker: Optional[_Worker] = None
_worker_lock = threading.Lock()


def _get_worker() -> _Worker:
    global _worker
    with _worker_lock:
        if _worker is None or not _worker.alive():
            root = find_chinhta()
            if root is None:
                raise RuntimeError(availability()[1])
            w = _Worker(root)
            w.start()
            if _worker is None:
                atexit.register(shutdown)
            _worker = w
        return _worker


def is_loaded() -> bool:
    return _worker is not None and _worker.alive()


def shutdown() -> None:
    global _worker
    with _worker_lock:
        if _worker is not None:
            _worker.close()
            _worker = None


# ----------------------------------------------------------------------------
# Sửa văn bản
# ----------------------------------------------------------------------------
@dataclass
class Fix:
    start: int          # vị trí trong văn bản ĐÃ SỬA (correct_text trả về)
    end: int
    wrong: str          # chữ OCR đọc được
    right: str          # gợi ý của ChinhtaAI
    category: str       # spelling | uncertain | formatting | ocr (các lần đọc OCR không khớp nhau)
    applied: bool       # True = đã thay vào văn bản; False = chỉ đánh dấu để xem lại

    def to_dict(self) -> dict:
        return asdict(self)


def _prepare_line(line: str) -> Tuple[str, List[int], str]:
    """Làm sạch dòng giống preprocess_text của worker nhưng giữ bảng vị trí về dòng gốc.

    Worker thay chuỗi '...' bằng một dấu cách và các ký tự ( ) / " - bằng dấu cách. Làm trước ở đây
    thì worker không đổi độ dài chuỗi nữa, nên vị trí start/end nó trả về khớp với chuỗi đã làm sạch;
    ``idx[i]`` là vị trí trong dòng gốc của ký tự thứ i (phần tử cuối = độ dài dòng gốc).
    Trả về (chuỗi gửi worker, idx, chuỗi đã làm sạch nhưng chưa che ký hiệu lẫn hoa/thường).
    """
    out: List[str] = []
    idx: List[int] = []
    i = 0
    while i < len(line):
        if line.startswith("...", i):
            j = i
            while j < len(line) and line[j] == ".":
                j += 1
            out.append(" ")
            idx.append(i)
            i = j
            continue
        ch = line[i]
        out.append(" " if ch in '()/"-' or ch in MARK_CHARS else ch)
        idx.append(i)
        i += 1
    idx.append(len(line))
    # Ký hiệu lẫn hoa/thường (NHNo, QyĐ, iPhone): ChinhtaAI (bản VBTM 2.4.1) gặp từ kiểu này mà không có
    # trong từ điển thì lỗi cả dòng (gọi SyllableParser.is_valid_vietnamese_syllable không tồn tại).
    # Thay bằng chữ X cùng độ dài: vị trí không đổi, ký hiệu gốc vẫn giữ nguyên trong văn bản.
    raw = "".join(out)
    clean = _MIXED_CASE.sub(lambda m: "X" * len(m.group(0)) if _is_mixed_case(m.group(0)) else m.group(0), raw)
    return clean, idx, raw


_MIXED_CASE = re.compile(r"[^\W\d_]{2,}")


def _is_mixed_case(word: str) -> bool:
    """Có cả chữ hoa lẫn chữ thường mà không phải kiểu Viết Hoa Đầu Từ (vd NHNo, QyĐ, tHực)."""
    return not word.isupper() and not word.islower() and not (word[0].isupper() and word[1:].islower())


def _should_scan(line: str) -> bool:
    """Bỏ qua dòng không có chữ, và dòng dài toàn chữ không dấu (tiếng Anh, mã, rác): mô hình chỉ
    biết tiếng Việt và sẽ «sửa» tiếng Anh thành tiếng Việt."""
    words = _WORD.findall(line)
    if not words:
        return False
    if len(words) >= 5 and not _VI_LETTERS.search(line):
        return False
    return True


_URL = re.compile(r"(?i)(?:https?\b|www\b).*")
_SENTENCE_END = re.compile(r"[.!?;:](?=\s|$)")


def _foreign_spans(line: str) -> List[Tuple[int, int]]:
    """Các câu (cắt theo . ! ? ; :) có từ 4 chữ trở lên mà không có chữ cái tiếng Việt nào –
    thường là tiếng Anh xen trong văn bản. Gợi ý rơi vào đây bị bỏ, không sửa cũng không đánh dấu."""
    spans: List[Tuple[int, int]] = []
    start = 0
    for m in list(_SENTENCE_END.finditer(line)) + [None]:
        end = m.end() if m else len(line)
        seg = line[start:end]
        if len(_WORD.findall(seg)) >= 4 and not _VI_LETTERS.search(seg):
            spans.append((start, end))
        start = end
    # Địa chỉ web: OCR hay chèn dấu cách vào giữa ("https ;//by vn. net"), nên bỏ qua đến hết dòng
    spans += [m.span() for m in _URL.finditer(line)]
    return spans


# Âm tiết tiếng Việt viết không dấu: phụ âm đầu? + nguyên âm (1–3) + âm cuối?. Từ không dấu không khớp
# mẫu này (banking, date, month, kx, ng) không phải tiếng Việt mất dấu, nên không sửa.
_VI_SYLLABLE = re.compile(
    r"^(?:ngh|ng|nh|ch|gh|gi|kh|ph|qu|th|tr|[bcdghklmnprstvx])?"
    r"[aeiouy]{1,3}"
    r"(?:ch|ng|nh|[cmnpt])?$"
)

def _is_syllable(word: str) -> bool:
    """Chữ có thể là một âm tiết tiếng Việt không (xét sau khi bỏ dấu): CĐCSTV, BTGĐU, Krông thì không."""
    base = unicodedata.normalize("NFD", word.lower()).replace("đ", "d")
    return bool(_VI_SYLLABLE.match("".join(c for c in base if not unicodedata.combining(c))))


def _is_title(word: str) -> bool:
    return len(word) > 1 and word[0].isupper() and word[1:].islower()


def _in_proper_name(line: str, start: int, end: int, right: str) -> bool:
    """Gợi ý có đổi một từ Viết Hoa đứng cạnh từ Viết Hoa khác (cách nhau đúng khoảng trắng) không –
    tức là tên người, tên đất. Từ bên cạnh phải là âm tiết tiếng Việt, để "Agribank Chí nhánh" không bị
    coi là tên riêng."""
    words = [(m.start(), m.end(), m.group(0)) for m in re.finditer(r"[^\W\d_]+", line)]
    inside = [i for i, (a, b, _) in enumerate(words) if start <= a and b <= end]
    repl = right.split()
    for k, i in enumerate(inside):
        a, b, w = words[i]
        if not _is_title(w) or (len(inside) == len(repl) and repl[k] == w):
            continue
        for j in (i - 1, i + 1):
            if 0 <= j < len(words):
                c, d, other = words[j]
                gap = line[d:a] if j < i else line[b:c]
                if gap and gap.isspace() and _is_title(other) and _is_syllable(other):
                    return True
    return False


_VV = re.compile(r"(?<!\w)V[ií]v(?!\w)")   # "V/v" (về việc) bị đọc thành "Vív"

_dict_words: Optional[set] = None


def _known_words() -> set:
    """Từ điển của ChinhtaAI (tudien.txt + tudung.txt), chữ thường."""
    global _dict_words
    if _dict_words is None:
        words: set = set()
        root = find_chinhta()
        for name in ("tudien.txt", "tudung.txt"):
            path = root / name if root else None
            if path and path.is_file():
                for line in path.read_text(encoding="utf-8", errors="replace").splitlines():
                    w = unicodedata.normalize("NFC", line.strip().lower())
                    if w and not w.startswith("#"):
                        words.add(w)
        _dict_words = words
    return _dict_words


def _letters_key(s: str) -> str:
    """Các chữ cái và dấu của một chuỗi, bỏ thứ tự – hai cách đặt dấu thanh (hoà/hòa) cho cùng khoá."""
    return "".join(sorted(unicodedata.normalize("NFD", s.lower())))


def _decide(m: dict, original: str, proper_name: bool = False) -> Optional[bool]:
    """True = tự sửa, False = chỉ đánh dấu, None = bỏ qua gợi ý này."""
    wrong, right = m.get("wrong") or "", m.get("right") or ""
    if not right or right == wrong:
        return None
    cat, sev = m.get("category", ""), m.get("severity", "")
    letters = "".join(_WORD.findall(wrong))
    if len(letters) <= 1:
        return None              # chữ cái đánh mục "d)", "g)": mô hình hay đoán thành "do", "9"
    if " " not in wrong.strip() and letters.isupper() and len(letters) <= 5 and right.isupper():
        return None              # chữ viết tắt in hoa đổi sang chữ viết tắt khác (HĐTV→HSNV): luôn sai
    if " " not in wrong.strip() and letters.isupper() and not _is_syllable(letters):
        return None              # chữ viết tắt dài (CĐCSTV→CÁC): không phải âm tiết tiếng Việt
    if any(tok.isascii() and not _VI_SYLLABLE.match(tok.lower()) for tok in _WORD.findall(wrong)):
        return None              # từ tiếng Anh (Banking, date, Copy) hoặc ký tự rác (kx, ng): không đoán
    if " " not in wrong.strip() and letters.isascii() and len(letters) <= 2:
        return None              # từ đơn không dấu 1–2 chữ cái (At, to, in): quá ngắn để đoán
    if cat == "formatting":
        if _letters_key(wrong) == _letters_key(right):
            return None          # chỉ đổi kiểu đặt dấu thanh: giữ như bản gốc
        toks = wrong.split()
        if len(toks) == 2 and toks[0] == toks[1] and _is_title(toks[0]):
            return None          # tên có hai chữ giống nhau (Linh Linh), không phải lặp từ
        return False             # lặp từ, lỗi kẹt Shift…: để người dùng xem
    if cat != "spelling" or sev != "error":
        return False
    if original != wrong:
        return False             # đoạn gốc có ký tự đã làm sạch (- / ( ) …): không thay mù
    if any(ch.isdigit() for ch in wrong) or proper_name:
        return False
    if letters.isupper() and len(letters) <= 4:
        return False             # tên riêng, chữ viết tắt in hoa ngắn
    if " " not in wrong.strip() and unicodedata.normalize("NFC", wrong.lower()) in _known_words():
        return False             # một từ đơn có thật đổi sang từ khác (gói→gối, rao→rào): chỉ đánh dấu
    return True


class WorkerLineError(RuntimeError):
    """ChinhtaAI báo lỗi khi phân tích một dòng (worker vẫn chạy tiếp được)."""


def _scan_entries(worker: "_Worker", entries: list, mode: str, errors: Optional[List[str]]) -> List[List[dict]]:
    """Quét các dòng bằng MỘT lần gọi worker cho cả trang; trả về danh sách gợi ý của từng dòng
    (start/end tính trong chuỗi của dòng đó).

    Gửi cả trang cho phép chế độ Ultra chạy mô hình theo lô (8 đoạn một lượt) thay vì 1–2 đoạn mỗi
    lần gọi, nhanh hơn nhiều. Các dòng nối bằng ". " (hoặc " " nếu dòng đã kết thúc bằng dấu câu):
    ChinhtaAI cắt đoạn theo dấu câu nên không có đoạn nào vắt qua hai dòng; gợi ý nào vẫn vắt qua
    ranh giới dòng thì bỏ. ChinhtaAI lỗi khi quét cả trang thì quét lại từng dòng để chỉ mất dòng lỗi."""
    if not entries:
        return []
    parts: List[str] = []
    starts: List[int] = []
    cur = 0
    for _, _, clean, _, _ in entries:
        if parts:
            sep = " " if parts[-1].rstrip()[-1:] in tuple(":.!?;") else ". "
            parts.append(sep)
            cur += len(sep)
        starts.append(cur)
        parts.append(clean)
        cur += len(clean)
    try:
        page_mistakes = worker.scan("".join(parts), mode)
    except WorkerLineError:
        return _scan_each_line(worker, entries, mode, errors)
    per_line: List[List[dict]] = [[] for _ in entries]
    for m in page_mistakes:
        s, e = int(m.get("start", 0)), int(m.get("end", 0))
        j = bisect.bisect_right(starts, s) - 1
        if j < 0:
            continue
        clean = entries[j][2]
        ls, le = s - starts[j], e - starts[j]
        if le > len(clean):
            continue         # vắt qua ranh giới hai dòng
        per_line[j].append(dict(m, start=ls, end=le))
    return per_line


def _scan_each_line(worker: "_Worker", entries: list, mode: str, errors: Optional[List[str]]) -> List[List[dict]]:
    result: List[List[dict]] = []
    for _, line, clean, _, _ in entries:
        try:
            result.append(worker.scan(clean, mode))
        except WorkerLineError as exc:
            if errors is not None:
                errors.append(f"{exc} | dòng: {line[:80]}")
            result.append([])
    return result


def correct_text(text: str, mode: str = SCAN_MODE,
                 errors: Optional[List[str]] = None) -> Tuple[str, List[Fix]]:
    """Sửa chính tả văn bản OCR, giữ nguyên cách xuống dòng.

    Trả về (văn bản đã tự sửa, danh sách Fix – vị trí tính trong văn bản đã sửa).
    Dòng nào ChinhtaAI báo lỗi (lỗi bên trong ChinhtaAI) thì giữ nguyên và ghi vào ``errors``."""
    if not text.strip():
        return text, []
    worker = _get_worker()

    # Các dòng cần quét: (vị trí dòng trong văn bản, dòng gốc, chuỗi gửi worker, idx, raw)
    entries = []
    pos = 0
    for line in text.split("\n"):
        if _should_scan(line):
            clean, idx, raw = _prepare_line(line)
            entries.append((pos, line, clean, idx, raw))
        pos += len(line) + 1

    found: List[Tuple[int, int, str, str, str, bool]] = []   # (start, end) trong văn bản gốc
    for (pos, line, clean, idx, raw), mistakes in zip(entries, _scan_entries(worker, entries, mode, errors)):
        foreign = _foreign_spans(line)
        protected = _protected_spans(line)
        vv = [m.span() for m in _VV.finditer(line)]
        found += [(pos + a, pos + b, line[a:b], "V/v", "spelling", True) for a, b in vv]
        last_end = -1
        for m in sorted(mistakes, key=lambda m: (m.get("start", 0), m.get("end", 0))):
            s, e = int(m.get("start", 0)), int(m.get("end", 0))
            if not (0 <= s < e <= len(clean)) or clean[s:e] != m.get("wrong"):
                continue     # vị trí không khớp: bỏ, không đoán
            if raw[s:e] != clean[s:e]:
                continue     # đụng vào ký hiệu đã che (NHNo…)
            if s < last_end:
                continue     # chồng lên gợi ý trước
            # e là vị trí ngay sau ký tự cuối: lấy vị trí gốc của ký tự cuối + 1
            os_, oe = idx[s], idx[e - 1] + 1
            if any(a <= os_ and oe <= b for a, b in foreign):
                continue     # nằm trong câu tiếng Anh
            if any(a < oe and os_ < b for a, b in vv):
                continue     # đã sửa thành "V/v"
            original = line[os_:oe]
            if _touches_protected(original, m.get("right") or "", os_, protected):
                continue     # đổi chữ nằm trong thuật ngữ nghiệp vụ đã viết đúng (Rút lãi, Báo mất, TGTK…)
            decision = _decide(m, original, _in_proper_name(line, os_, oe, m.get("right") or ""))
            if decision is None:
                continue
            found.append((pos + os_, pos + oe, original, m["right"], m.get("category", ""), decision))
            last_end = e

    found.sort(key=lambda f: f[0])

    # Áp các gợi ý tự sửa và tính lại vị trí trong văn bản mới
    out: List[str] = []
    fixes: List[Fix] = []
    cursor = 0
    new_len = 0
    for s, e, wrong, right, cat, applied in found:
        chunk = text[cursor:s]
        out.append(chunk)
        new_len += len(chunk)
        piece = right if applied else wrong
        out.append(piece)
        fixes.append(Fix(new_len, new_len + len(piece), wrong, right, cat, applied))
        new_len += len(piece)
        cursor = e
    out.append(text[cursor:])
    return "".join(out), fixes


def add_doubts(original: str, fixes: List[Fix], doubts: List[Tuple[int, int, str]]) -> List[Fix]:
    """Thêm các chỗ OCR đọc không chắc (tesseract_engine.ocr_careful) vào danh sách Fix, chỉ để tô vàng.

    ``doubts`` tính vị trí trong văn bản OCR ``original``, còn ``fixes`` tính trong văn bản đã sửa chính tả,
    nên phải dời vị trí theo các chỗ đã sửa trước đó. Chỗ đã có trong ``fixes`` thì bỏ qua."""
    merged = list(fixes)
    ordered = sorted(fixes, key=lambda f: f.start)
    k = shift = 0                 # shift = vị trí mới - vị trí gốc sau k chỗ sửa đầu tiên
    for start, end, other in doubts:
        while k < len(ordered) and ordered[k].start - shift + len(ordered[k].wrong) <= start:
            shift += (ordered[k].end - ordered[k].start) - len(ordered[k].wrong)
            k += 1
        if k < len(ordered) and ordered[k].start - shift < end:
            continue              # trùng chỗ đã sửa / đã đánh dấu
        merged.append(Fix(start + shift, end + shift, original[start:end], other, "ocr", False))
    return sorted(merged, key=lambda f: f.start)


def mark(text: str, fixes: List[Fix]) -> str:
    """Chèn ký tự đánh dấu quanh các chỗ đã sửa / cần xem, cho docx_export tô màu."""
    parts: List[str] = []
    cursor = 0
    for f in sorted(fixes, key=lambda f: f.start):
        if f.start < cursor:
            continue
        a, b = MARK_APPLIED if f.applied else MARK_REVIEW
        parts += [text[cursor:f.start], a, text[f.start:f.end], b]
        cursor = f.end
    parts.append(text[cursor:])
    return "".join(parts)


if __name__ == "__main__":   # thử nhanh: python spell_correct.py "văn bản cần sửa"
    import sys

    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass
    sample = " ".join(sys.argv[1:]) or "Kết quả cống tác năm 2026 về văn đề thông nhất kế hoach."
    t0 = time.time()
    fixed, fx = correct_text(sample)
    print(f"({time.time() - t0:.1f}s)\n{sample}\n{fixed}")
    for f in fx:
        print(("  SỬA  " if f.applied else "  XEM  ") + f"{f.wrong!r} -> {f.right!r} [{f.category}]")
    shutdown()
