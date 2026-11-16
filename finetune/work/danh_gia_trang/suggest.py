"""Gợi ý sửa nhãn: so từng từ nhãn với OCR (ocr_review.tsv), chấm bằng tần suất bigram trong toàn bộ nhãn
+ từ điển vie. In ra danh sách để duyệt tay -> sugg.tsv"""
import glob, re, unicodedata, difflib
from collections import Counter
from pathlib import Path
S = Path(__file__).parent
D = Path(r"E:\ProjectWeb\OCR VINTERN\finetune\data")
nf = lambda s: unicodedata.normalize("NFC", s)
W = {nf(w.strip()).lower() for w in open(S / "vie_words.txt", encoding="utf-8")}
core = lambda w: re.sub(r"^[^\w]+|[^\w]+$", "", w)
lines = []
uni, bi = Counter(), Counter()
for f in glob.glob(str(D / "*" / "*.gt.txt")):
    t = nf(open(f, encoding="utf-8").read().strip())
    ws = [core(w).lower() for w in t.split()]
    uni.update(ws); bi.update(zip(ws, ws[1:]))
    for w in ws:
        if w.isalpha(): W.add(w) if uni[w] >= 5 else None
for ds in sorted(D.glob("agribank*")):
    ocr = {}
    for l in open(ds / "ocr_review.tsv", encoding="utf-8"):
        p = l.rstrip("\n").split("\t")
        if len(p) >= 3 and not l.startswith("#"):
            ocr[p[0]] = nf(p[2])
    for png, o in ocr.items():
        gf = ds / (png[:-4] + ".gt.txt")
        if gf.exists():
            lines.append((ds.name, png, nf(gf.read_text(encoding="utf-8").strip()), o))
out = []
for ds, png, g, o in lines:
    gw, ow = g.split(), o.split()
    sm = difflib.SequenceMatcher(None, gw, ow, autojunk=False)
    for tag, a, b, c, d in sm.get_opcodes():
        if tag != "replace" or b - a != d - c:
            continue
        for k in range(b - a):
            i = a + k
            G, O = gw[i], ow[c + k]
            gc, oc = core(G).lower(), core(O).lower()
            prv = core(gw[i - 1]).lower() if i > 0 else None
            nxt = core(gw[i + 1]).lower() if i + 1 < len(gw) else None
            reason = None
            if gc == oc and core(G) != core(O):   # chỉ khác hoa/thường
                cg, co = core(G), core(O)
                if cg[:1].isupper() and co[:1].islower() and i > 0 and gw[i-1][-1:] not in ".:;!?)" and not cg.isupper() and cg[1:] == co[1:]:
                    reason = "case"
            elif gc and oc and gc != oc:
                sg = (bi[(prv, gc)] if prv else 0) + (bi[(gc, nxt)] if nxt else 0)
                so = (bi[(prv, oc)] if prv else 0) + (bi[(oc, nxt)] if nxt else 0)
                g_oov = gc.isalpha() and gc not in W
                o_ok = oc in W or not oc.isalpha()
                if g_oov and o_ok:
                    reason = f"oov g={uni[gc]} o={uni[oc]}"
                elif so >= 3 and sg <= 1 and so >= 4 * max(sg, 1) and o_ok:
                    reason = f"bigram g={sg} o={so}"
            if reason:
                ctx = " ".join(gw[max(0, i-3):i]) + " [" + G + "→" + O + "] " + " ".join(gw[i+1:i+4])
                out.append(f"{len(out)+1}\t{ds}\t{png}\t{G}\t{O}\t{reason}\t{ctx}")
(S / "sugg.tsv").write_text("\n".join(out), encoding="utf-8")
print(len(out), "goi y")
