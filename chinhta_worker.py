"""Khởi động worker.py của ChinhtaAI kèm các bản vá lúc chạy (không sửa file nào của ChinhtaAI/VBTM).

spell_correct.py chạy file này bằng Python nhúng của ChinhtaAI:

    <ChinhtaAI>\\python_embed\\python.exe -u chinhta_worker.py <thư mục ChinhtaAI>

1. ``HybridSpeller._find_closest_word`` (tìm từ gần nhất trong từ điển ~79.000 từ khi gặp từ lạ) của bản
   gốc tính khoảng cách Levenshtein đầy đủ bằng Python với MỌI từ: 5–7 giây mỗi lần gọi, chiếm khoảng 95%
   thời gian quét một trang OCR (mô hình AI chỉ chiếm chưa tới 1 giây). Bản thay thế cho CÙNG kết quả
   (cùng thứ tự duyệt từ điển, cùng luật chọn) nhưng chỉ xét từ có độ dài chênh <= max_distance và dừng
   tính sớm khi khoảng cách đã vượt ngưỡng.
2. ``SyllableParser.is_valid_vietnamese_syllable`` được speller gọi (chế độ Ultra, từ lẫn hoa/thường)
   nhưng không có trong bản VBTM 2.4.1, làm hỏng cả lần quét: bổ sung.
3. Nạp thêm từ điển nghiệp vụ (biến môi trường ``CHINHTA_EXTRA_DICTS``) sau khi ChinhtaAI nạp từ điển của nó.
"""
from __future__ import annotations

import heapq
import os
import runpy
import sys

ROOT = os.path.abspath(sys.argv[1] if len(sys.argv) > 1 else os.getcwd())
sys.path.insert(0, ROOT)
os.chdir(ROOT)

from core import speller as _speller  # noqa: E402
from core.syllable_parser import SyllableParser  # noqa: E402


def _bounded_edit_distance(a: str, b: str, bound: int) -> int:
    """Levenshtein(a, b) nếu <= bound, ngược lại trả về bound + 1 (dừng sớm)."""
    if bound < 0:
        return 0 if a == b else 1
    la, lb = len(a), len(b)
    if abs(la - lb) > bound:
        return bound + 1
    if la < lb:
        a, b, la, lb = b, a, lb, la
    if lb == 0:
        return la if la <= bound else bound + 1
    prev = list(range(lb + 1))
    for i in range(1, la + 1):
        ca = a[i - 1]
        cur = [i] + [0] * lb
        row_min = i
        for j in range(1, lb + 1):
            v = prev[j - 1] + (ca != b[j - 1])
            d = prev[j] + 1
            if d < v:
                v = d
            d = cur[j - 1] + 1
            if d < v:
                v = d
            cur[j] = v
            if v < row_min:
                row_min = v
        if row_min > bound:
            return bound + 1
        prev = cur
    return prev[lb] if prev[lb] <= bound else bound + 1


try:
    import numpy as np
except ImportError:      # ChinhtaAI của VBTM có kèm numpy; không có thì dùng vòng lặp Python
    np = None


def _build_index(self) -> None:
    """Chia từ điển theo độ dài, giữ thứ tự duyệt của set valid_words (để kết quả giống hệt bản gốc).
    Với numpy: mỗi độ dài L có ma trận mã ký tự (n, L) và vị trí của từng từ trong thứ tự duyệt."""
    index: dict = {}
    for pos, w in enumerate(self.valid_words):
        index.setdefault(len(w), []).append((pos, w))
    self._fcw_index = index
    if np is not None:
        self._fcw_np = {
            L: (np.array([[ord(c) for c in w] for _, w in items], dtype=np.int32).reshape(len(items), L),
                np.array([p for p, _ in items], dtype=np.int64),
                [w for _, w in items])
            for L, items in index.items()
        }
    self._fcw_size = len(self.valid_words)


def _bucket_distances(query, codes):
    """Levenshtein từ query tới từng hàng của codes (các từ cùng độ dài), tính đồng loạt bằng numpy."""
    n, L = codes.shape
    prev = np.tile(np.arange(L + 1, dtype=np.int32), (n, 1))
    for i, ch in enumerate(query, 1):
        cur = np.empty_like(prev)
        cur[:, 0] = i
        neq = (codes != ord(ch)).astype(np.int32)
        for j in range(1, L + 1):
            cur[:, j] = np.minimum(np.minimum(prev[:, j] + 1, cur[:, j - 1] + 1), prev[:, j - 1] + neq[:, j - 1])
        prev = cur
    return prev[:, L]


def _find_closest_word_fast(self, word, max_distance=2):
    """Như HybridSpeller._find_closest_word gốc (cùng kết quả), nhanh hơn nhiều lần.

    Bản gốc duyệt valid_words theo thứ tự, nhận từ khi khoảng cách < khoảng cách tốt nhất hiện có, bỏ qua
    từ cách 1 mà chỉ khác ký tự đầu. Kết quả đó chính là: từ ĐẦU TIÊN (theo thứ tự duyệt) có khoảng cách
    nhỏ nhất trong số các từ không bị luật trên loại."""
    word_lower = word.lower()
    if self._is_valid_word(word_lower):
        return None
    if getattr(self, "_fcw_size", -1) != len(self.valid_words):
        _build_index(self)
    n = len(word_lower)
    lengths = range(max(0, n - max_distance), n + max_distance + 1)

    def excluded(w, d):
        return d == 1 and n >= 2 and len(w) >= 2 and word_lower[1:] == w[1:]

    if np is None:
        buckets = [self._fcw_index.get(L, []) for L in lengths]
        best_match, best_distance = None, max_distance + 1
        for _, valid_word in heapq.merge(*buckets):
            distance = _bounded_edit_distance(word_lower, valid_word, best_distance - 1)
            if distance < best_distance and not excluded(valid_word, distance):
                best_distance, best_match = distance, valid_word
        return best_match if best_distance <= max_distance else None

    best = None   # (khoảng cách, vị trí, từ)
    for L in lengths:
        if L not in self._fcw_np:
            continue
        codes, positions, words = self._fcw_np[L]
        if L == 0:
            dist = np.full(len(words), n, dtype=np.int32)
        else:
            dist = _bucket_distances(word_lower, codes)
        for k in np.flatnonzero(dist <= max_distance):
            d, p, w = int(dist[k]), int(positions[k]), words[k]
            if excluded(w, d):
                continue
            if best is None or (d, p) < best[:2]:
                best = (d, p, w)
    return best[2] if best is not None else None


def _is_valid_vietnamese_syllable(cls, word) -> bool:
    w = (word or "").strip().lower()
    if not w or not w.isalpha():
        return False
    onset, nucleus, coda, _ = cls.parse(w)
    return (
        bool(nucleus)
        and len(nucleus) <= 3
        and all(c in cls.VOWEL_TABLE for c in nucleus)
        and onset in cls.VALID_ONSETS
        and coda in cls.VALID_CODAS
    )


def _extra_terms() -> list:
    """Từ / cụm từ trong các từ điển nghiệp vụ (vd dictionaries/agribank.txt) mà spell_correct.py truyền qua
    biến môi trường CHINHTA_EXTRA_DICTS (các đường dẫn cách nhau bằng os.pathsep)."""
    import unicodedata

    terms = []
    for path in os.environ.get("CHINHTA_EXTRA_DICTS", "").split(os.pathsep):
        if path and os.path.isfile(path):
            with open(path, encoding="utf-8") as fh:
                for line in fh:
                    t = " ".join(unicodedata.normalize("NFC", line).split())
                    if t and not t.startswith("#"):
                        terms.append(t.lower())
    return terms


_EXTRA_TERMS = _extra_terms()


def _add_extra_terms(self) -> None:
    """Nạp từ điển nghiệp vụ giống cách ChinhtaAI nạp tudung.txt: là từ đúng, cụm từ là từ ghép chuẩn."""
    er = getattr(self, "expert_rules", None)
    for t in _EXTRA_TERMS:
        self.custom_words.add(t)
        if " " in t:
            self.custom_words.add(t.replace(" ", "_"))
        if er is not None:
            er.vbtm_words.add(t)
            if " " in t:
                er.compound_words.add(t)


def _wrap(method):
    def wrapper(self, *args, **kwargs):
        result = method(self, *args, **kwargs)
        _add_extra_terms(self)
        return result
    return wrapper


_speller.HybridSpeller._find_closest_word = _find_closest_word_fast
if _EXTRA_TERMS:
    _speller.HybridSpeller.__init__ = _wrap(_speller.HybridSpeller.__init__)
    _speller.HybridSpeller.reload_dictionaries = _wrap(_speller.HybridSpeller.reload_dictionaries)
if not hasattr(SyllableParser, "is_valid_vietnamese_syllable"):
    SyllableParser.is_valid_vietnamese_syllable = classmethod(_is_valid_vietnamese_syllable)

if __name__ == "__main__":
    sys.argv = [os.path.join(ROOT, "worker.py")]
    runpy.run_path(os.path.join(ROOT, "worker.py"), run_name="__main__")
