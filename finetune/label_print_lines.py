"""Gán nhãn dòng CHỮ IN thật (data/in_that, do cut_print_lines.py cắt) bằng ĐỒNG THUẬN của các bộ đọc độc lập.

  python label_print_lines.py tess                 3 model Tesseract đọc mọi dòng -> readings.tsv
  python label_print_lines.py vintern [--max N]    Vintern đọc các dòng được chọn (6 dòng ghép 1 ảnh) -> vintern.tsv
                                                   (ghi dần, chạy lại thì đọc tiếp)
  python label_print_lines.py apply                ghi .gt.txt theo luật đồng thuận, eval_list.txt = dòng văn bản kiểm tra

Luật nhãn (chữ đã chuẩn hoá NFC, gộp khoảng trắng):
  khop  Vintern == vie_agri                          -> nhãn = vie_agri (dòng "dễ", giữ để ôn lại)
  sua   Vintern != vie_agri nhưng == vie hoặc == vie_agri_sotay -> nhãn = Vintern (dòng vie_agri đọc SAI: quý nhất)
  còn lại: bỏ (không ai xác nhận).
Vintern hay viết hoa chữ đầu dòng và có thể bỏ sót dòng khi ghép ảnh; chỉ nhận khi trùng khớp nên các lỗi đó chỉ
làm giảm số dòng, không sinh nhãn sai. Lỗi chung của cả hai bộ đọc vẫn có thể lọt — tỉ lệ thấp vì hai model khác hẳn nhau.
"""
import argparse
import difflib
import random
import shutil
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
sys.path.insert(0, str(HERE))
import ft  # noqa: E402

D = HERE / "data" / "in_that"
MODELS = {"a": "vie_agri", "b": "vie", "c": "vie_agri_sotay"}


def rows():
    out = []
    for l in (D / "candidates.tsv").read_text(encoding="utf-8").splitlines()[1:]:
        c = l.split("\t")
        if len(c) >= 7:
            out.append({"id": c[0], "pdf": c[1], "test": c[6] == "test"})
    return out


def read_tsv(name: str) -> dict:
    p = D / name
    out = {}
    if p.is_file():
        for l in p.read_text(encoding="utf-8").splitlines():
            c = l.split("\t")
            if len(c) >= 2:
                out[c[0]] = c[1:]
    return out


def cmd_tess(_a) -> None:
    rs = rows()
    ft.TESSDATA.mkdir(parents=True, exist_ok=True)
    res = {}
    for k, m in MODELS.items():
        shutil.copy2(ft.BASE_TRAINEDDATA.with_name(f"{m}.traineddata"), ft.TESSDATA / f"zz_{m}.traineddata")
        t0 = time.time()
        res[k] = ft.recognize(f"zz_{m}", [D / f"{r['id']}.png" for r in rs])
        (ft.TESSDATA / f"zz_{m}.traineddata").unlink(missing_ok=True)
        print(f"  {m}: {len(rs)} dong, {time.time() - t0:.0f}s", flush=True)
    with open(D / "readings.tsv", "w", encoding="utf-8", newline="") as fh:
        for i, r in enumerate(rs):
            fh.write("\t".join([r["id"], res["a"][i], res["b"][i], res["c"][i]]) + "\n")
    dis = sum(1 for i in range(len(rs)) if len({res[k][i] for k in res}) > 1)
    print(f"Xong: {len(rs)} dong, {dis} dong cac model Tesseract doc khac nhau.")


def stack(paths):
    from PIL import Image
    ims = [Image.open(p).convert("L") for p in paths]
    H = 48
    ims = [i.resize((max(1, int(i.width * H / i.height)), H)) for i in ims]
    W = max(i.width for i in ims) + 20
    c = Image.new("L", (W, len(ims) * (H + 24) + 20), 255)
    y = 10
    for i in ims:
        c.paste(i, (10, y))
        y += H + 24
    return c.convert("RGB")


def align(refs: list[str], outs: list[str]) -> list[str]:
    """Gán từng dòng Vintern trả về cho đúng ảnh (theo độ giống với chữ Tesseract đọc), không theo thứ tự."""
    res = [""] * len(refs)
    used = set()
    pairs = sorted(((difflib.SequenceMatcher(None, r, o).ratio(), i, j) for i, r in enumerate(refs)
                    for j, o in enumerate(outs)), reverse=True)
    for s, i, j in pairs:
        if s < 0.6 or res[i] or j in used:
            continue
        res[i] = outs[j]
        used.add(j)
    return res


def cmd_vintern(a) -> None:
    import ocr_engine as oe
    rd = read_tsv("readings.tsv")
    done = read_tsv("vintern.tsv")
    # Dòng của văn bản kiểm tra không gán nhãn tự động (nhãn kiểm tra phải do người đọc)
    rs = [r for r in rows() if r["id"] in rd and r["id"] not in done and not r["test"]]
    # Ưu tiên: dòng vie_agri và vie_agri_sotay đọc khác nhau (model đang phân vân; vie gốc khác thì thường do vie
    # gốc kém), rồi một phần dòng đồng ý để ôn lại
    dis = [r for r in rs if rd[r["id"]][0] != rd[r["id"]][2]]
    agree = [r for r in rs if rd[r["id"]][0] == rd[r["id"]][2]]
    random.Random(5).shuffle(dis)
    random.Random(5).shuffle(agree)
    n_dis = min(len(dis), int(a.max * (1 - a.agree_share))) if a.max else len(dis)
    n_agree = (a.max - n_dis) if a.max else int(n_dis * a.agree_share / (1 - a.agree_share))
    todo = dis[:n_dis] + agree[:n_agree]
    random.Random(6).shuffle(todo)        # trộn để dừng giữa chừng vẫn có đủ hai loại
    print(f"Vintern se doc {len(todo)} dong ({len(dis)} dong Tesseract doc khac nhau).", flush=True)
    oe.engine.load()
    K = 6
    t0 = time.time()
    with open(D / "vintern.tsv", "a", encoding="utf-8", newline="") as fh:
        for s in range(0, len(todo), K):
            grp = todo[s:s + K]
            out, _ = oe.engine.ocr(stack([D / f"{r['id']}.png" for r in grp]), max_num=6, max_new_tokens=60 * K)
            outs = [ft.clean_text(x) for x in out.split("\n") if x.strip()]
            for r, v in zip(grp, align([rd[r["id"]][0] for r in grp], outs)):
                fh.write(f"{r['id']}\t{v}\n")
            fh.flush()
            n = s + len(grp)
            if n % 120 < K or n == len(todo):
                el = time.time() - t0
                print(f"  {n}/{len(todo)} dong, {el / 60:.0f} phut, con khoang {el / n * (len(todo) - n) / 60:.0f} phut",
                      flush=True)


def cmd_apply(_a) -> None:
    rd, vt = read_tsv("readings.tsv"), read_tsv("vintern.tsv")
    n = {"khop": 0, "sua": 0, "bo": 0}
    test = []
    for r in rows():
        rid = r["id"]
        gt = D / f"{rid}.gt.txt"
        gt.unlink(missing_ok=True)
        if rid not in rd or rid not in vt:
            continue
        a, b, c = rd[rid]
        v = vt[rid][0]
        if not v:
            n["bo"] += 1
            continue
        if v == a:
            lab, kind = a, "khop"
        elif v in (b, c):
            lab, kind = v, "sua"
        else:
            n["bo"] += 1
            continue
        gt.write_text(lab + "\n", encoding="utf-8")
        n[kind] += 1
        if r["test"]:
            test.append(rid)
    (D / "eval_list.txt").write_text("\n".join(sorted(test)) + "\n", encoding="utf-8")
    print(f"Nhan: khop {n['khop']}, sua (vie_agri doc sai) {n['sua']}, bo {n['bo']}; "
          f"{len(test)} dong thuoc van ban kiem tra (eval_list.txt).")


def main() -> None:
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("tess").set_defaults(func=cmd_tess)
    p = sub.add_parser("vintern")
    p.add_argument("--max", type=int, default=0)
    p.add_argument("--agree-share", type=float, default=0.2, help="phần dòng các model đồng ý (ôn lại) trong số dòng đọc")
    p.set_defaults(func=cmd_vintern)
    sub.add_parser("apply").set_defaults(func=cmd_apply)
    a = ap.parse_args()
    a.func(a)


if __name__ == "__main__":
    main()
