import glob, re, unicodedata
from collections import Counter, defaultdict
from pathlib import Path
W = {unicodedata.normalize("NFC", w.strip()).lower() for w in open(Path(__file__).parent / "vie_words.txt", encoding="utf-8")}
# thêm từ vựng times_arial (văn bản sạch)
for f in glob.glob(r"E:\ProjectWeb\OCR VINTERN\finetune\data\times_arial\*.gt.txt"):
    for t in re.findall(r"[^\W\d_]+", unicodedata.normalize("NFC", open(f, encoding="utf-8").read())):
        W.add(t.lower())
cnt = Counter(); where = defaultdict(list)
for f in sorted(glob.glob(r"E:\ProjectWeb\OCR VINTERN\finetune\data\agribank*\*.gt.txt")):
    t = unicodedata.normalize("NFC", open(f, encoding="utf-8").read().strip())
    for tok in re.findall(r"[^\W\d_]+", t):
        if tok.lower() not in W:
            cnt[tok] += 1; where[tok].append((Path(f).parent.name, Path(f).name[:-7], t))
print(len(cnt), "token la,", sum(cnt.values()), "lan")
out = []
for tok, n in sorted(cnt.items(), key=lambda x: (-x[1], x[0])):
    out.append(f"{n}\t{tok}\t{where[tok][0][0]}\t{where[tok][0][2]}")
Path(__file__).parent.joinpath("oov.tsv").write_text("\n".join(out), encoding="utf-8")
