"""In các dòng lỗi (nhãn vs đoạn OCR khớp) cho văn bản chỉ định. errlines.py <model> <substr_pdf> [out]"""
import json, sys, re, unicodedata, difflib
from pathlib import Path
import numpy as np
S = Path(__file__).parent
mdl, key = sys.argv[1], sys.argv[2]
r = json.loads((S / "page_eval/result.json").read_text(encoding="utf-8"))[mdl]
def norm(s):
    s = unicodedata.normalize("NFC", s)
    s = s.replace("“", '"').replace("”", '"').replace("‘", "'").replace("’", "'").replace("–", "-")
    return re.sub(r"\s+", " ", s).strip()
def sg(p, t):
    tb = np.frombuffer(t.encode("utf-32-le"), dtype=np.uint32); n = len(tb)
    prev = np.zeros(n + 1, dtype=np.int32); idx = np.arange(n + 1, dtype=np.int32)
    for i, ch in enumerate(p, 1):
        cost = (tb != ord(ch)).astype(np.int32)
        T = np.empty(n + 1, dtype=np.int32); T[0] = i
        T[1:] = np.minimum(prev[1:] + 1, prev[:-1] + cost)
        prev = np.minimum.accumulate(T - idx) + idx
    return prev
out = []
for k, (e, c, det) in r.items():
    if key not in k: continue
    pdf, pno = k.split("#")
    txt = (S / "page_eval" / f"{mdl}__{Path(pdf).stem}_p{int(pno):03d}.txt").read_text(encoding="utf-8")
    flat = norm(txt)
    for err, g in det:
        if err == 0: continue
        end = int(sg(g, flat).argmin())
        st = end - int(sg(g[::-1], flat[:end][::-1]).argmin())
        o = flat[st:end]
        sm = difflib.SequenceMatcher(None, g, o, autojunk=False)
        ops = [f"[{g[a:b]}→{o[c2:d]}]" for t, a, b, c2, d in sm.get_opcodes() if t != "equal"]
        out.append(f"{k.split('/')[-1][:8]}#{pno}\t{err}\tGT : {g}\n\t\tOCR: {o}\n\t\t{' '.join(ops)}")
Path(sys.argv[3] if len(sys.argv) > 3 else S / f"err_{key}.txt").write_text("\n".join(out), encoding="utf-8")
print(len(out), "dong loi")
