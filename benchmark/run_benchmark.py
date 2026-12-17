"""Chấm điểm OCR tiếng Việt cho các model trong app trên bộ ảnh benchmark/data/.

Chạy tất cả:     .venv\\Scripts\\python.exe benchmark\\run_benchmark.py
Chỉ một model:   .venv\\Scripts\\python.exe benchmark\\run_benchmark.py --engines tesseract
Chỉ dựng báo cáo từ kết quả đã có:  ... run_benchmark.py --report-only
Sửa chính tả sau OCR (ChinhtaAI):   ... run_benchmark.py --engines tesseract_ct tesseract_ft_ct
  (dùng lại văn bản Tesseract đã lưu trong results/tesseract*.json nếu có, nên không cần cài Tesseract)
Chạy lại từ đầu (bỏ kết quả cũ):    ... run_benchmark.py --fresh

Kết quả: benchmark/KET_QUA.md, benchmark/results/*.json, văn bản từng model trong benchmark/results/outputs/.
Thước đo (càng thấp càng tốt):
  CER = số ký tự phải thêm/xoá/sửa để ra đáp án, chia cho số ký tự của đáp án.
  WER = như trên nhưng tính theo từ (tiếng).
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
import unicodedata
from pathlib import Path

os.environ.setdefault("HF_HUB_OFFLINE", "1")
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from PIL import Image  # noqa: E402

BENCH_DIR = Path(__file__).resolve().parent
DATA_DIR = BENCH_DIR / "data"
RESULTS_DIR = BENCH_DIR / "results"
REPORT = BENCH_DIR / "KET_QUA.md"
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff"}

ENGINES = {
    "tesseract": "Tesseract 5 (vie, tessdata_best)",
    "tesseract_ft": "Tesseract 5 (vie_ft, fine-tune)",
    "tesseract_ct": "Tesseract 5 (vie) + sửa chính tả AI",
    "tesseract_ft_ct": "Tesseract 5 (vie_ft, fine-tune) + sửa chính tả AI",
    "vintern": "Vintern-1B-v3_5 (6 ô)",
    "vintern12": "Vintern-1B-v3_5 (12 ô)",
}
FT_MODEL = "vie_ft"   # model chấm ở cột tesseract_ft, đổi bằng --ft-model
# 12 ô chậm hơn nhiều nên chỉ chạy trên các ca chữ nhỏ / dày, nơi độ chi tiết ảnh có ý nghĩa
VINTERN12_CASES = {"03_tahoma_nho", "10_a4_day_chu", "12_phan_giai_thap"}


# ----------------------------------------------------------------------------
# Thước đo
# ----------------------------------------------------------------------------
def normalize(text: str) -> str:
    """Bỏ khác biệt không phải lỗi nhận dạng: xuống dòng, ký hiệu markdown, kiểu dấu nháy."""
    text = unicodedata.normalize("NFC", text)
    for a, b in (("“", '"'), ("”", '"'), ("‘", "'"), ("’", "'"), ("–", "-"), ("—", "-"), (" ", " ")):
        text = text.replace(a, b)
    lines = [l for l in text.split("\n") if not ("|" in l and re.fullmatch(r"[\s|:\-]+", l))]
    text = re.sub(r"[|*#`]", " ", "\n".join(lines))
    return re.sub(r"\s+", " ", text).strip()


def strip_diacritics(text: str) -> str:
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    return text.replace("đ", "d").replace("Đ", "D")


def levenshtein(a, b) -> int:
    if len(a) < len(b):
        a, b = b, a
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def score(truth: str, output: str) -> dict:
    t, o = normalize(truth), normalize(output)
    tw, ow = t.split(), o.split()
    return {
        "cer": levenshtein(t, o) / max(len(t), 1),
        "wer": levenshtein(tw, ow) / max(len(tw), 1),
        "cer_khong_dau": levenshtein(strip_diacritics(t), strip_diacritics(o)) / max(len(t), 1),
        "cer_khong_hoa_thuong": levenshtein(t.lower(), o.lower()) / max(len(t), 1),
        "ti_le_do_dai": len(o) / max(len(t), 1),  # < 100%: model bỏ sót chữ
        "chars": len(t),
        "words": len(tw),
    }


# ----------------------------------------------------------------------------
# Dữ liệu và chạy model
# ----------------------------------------------------------------------------
def load_cases() -> list[dict]:
    meta = {}
    meta_file = DATA_DIR / "cases.json"
    if meta_file.exists():
        meta = {c["name"]: c for c in json.loads(meta_file.read_text(encoding="utf-8"))}
    cases = []
    for img in sorted(DATA_DIR.iterdir()):
        if img.suffix.lower() not in IMAGE_EXTS or not img.with_suffix(".txt").exists():
            continue
        m = meta.get(img.stem, {})
        cases.append({
            "name": img.stem,
            "image": img,
            "truth": img.with_suffix(".txt").read_text(encoding="utf-8"),
            "desc": m.get("desc", img.name),
            "group": m.get("group", "Tự thêm"),
        })
    return cases


def run_engine(engine_id: str, cases: list[dict], fresh: bool):
    RESULTS_DIR.mkdir(parents=True, exist_ok=True)
    result_file = RESULTS_DIR / f"{engine_id}.json"
    results = {} if fresh or not result_file.exists() else json.loads(result_file.read_text(encoding="utf-8"))
    out_dir = RESULTS_DIR / "outputs" / engine_id
    out_dir.mkdir(parents=True, exist_ok=True)

    if engine_id.startswith("tesseract"):
        import tesseract_engine

        lang = FT_MODEL if engine_id == "tesseract_ft" else "vie"
        if engine_id == "tesseract_ft" and results.get("_model", "vie_ft") != lang:
            results = {}   # kết quả cũ là của model fine-tune khác: chấm lại từ đầu
        if engine_id == "tesseract_ft":
            results["_model"] = lang

        def ocr(img):
            return tesseract_engine.ocr(img, psm=3, dpi=None, join_lines=False, lang=lang)
    else:
        from ocr_engine import DEFAULT_PROMPT, engine

        engine.load()
        max_num = 12 if engine_id == "vintern12" else 6

        def ocr(img):  # đúng cấu hình mặc định của app (chế độ Nhanh)
            text, _ = engine.ocr(img, DEFAULT_PROMPT, max_num=max_num, num_beams=1,
                                 max_new_tokens=2048, repetition_penalty=1.1)
            return text

    for case in cases:
        if engine_id == "vintern12" and case["name"] not in VINTERN12_CASES:
            continue
        if case["name"] in results:
            continue
        img = Image.open(case["image"]).convert("RGB")
        t0 = time.time()
        text = ocr(img)
        seconds = time.time() - t0
        results[case["name"]] = {"text": text, "seconds": round(seconds, 2)}
        (out_dir / f"{case['name']}.txt").write_text(text, encoding="utf-8")
        result_file.write_text(json.dumps(results, ensure_ascii=False, indent=1), encoding="utf-8")
        s = score(case["truth"], text)
        print(f"[{engine_id}] {case['name']}: CER {s['cer']:.1%}  WER {s['wer']:.1%}  {seconds:.1f}s", flush=True)


def run_spell_engine(engine_id: str, cases: list[dict], fresh: bool):
    """Tesseract (hoặc bản fine-tune) rồi sửa chính tả bằng ChinhtaAI (spell_correct.py).

    Văn bản Tesseract lấy lại từ results/<engine gốc>.json nếu đã có (chấm cùng một đầu ra OCR,
    chỉ khác bước sửa chính tả); chưa có thì chạy Tesseract. Thời gian = OCR + sửa chính tả."""
    import spell_correct

    ok, why = spell_correct.availability()
    if not ok:
        sys.exit(why)
    base_id = engine_id[: -len("_ct")]
    base_file = RESULTS_DIR / f"{base_id}.json"
    base = json.loads(base_file.read_text(encoding="utf-8")) if base_file.exists() else {}
    lang = base.get("_model") or (FT_MODEL if base_id == "tesseract_ft" else "vie")
    result_file = RESULTS_DIR / f"{engine_id}.json"
    results = {} if fresh or not result_file.exists() else json.loads(result_file.read_text(encoding="utf-8"))
    if results.get("_model", lang) != lang:
        results = {}
    results["_model"] = lang
    out_dir = RESULTS_DIR / "outputs" / engine_id
    out_dir.mkdir(parents=True, exist_ok=True)

    for case in cases:
        if case["name"] in results:
            continue
        if case["name"] in base:
            text, ocr_seconds = base[case["name"]]["text"], base[case["name"]]["seconds"]
        else:
            import tesseract_engine

            img = Image.open(case["image"]).convert("RGB")
            t0 = time.time()
            text = tesseract_engine.ocr(img, psm=3, dpi=None, join_lines=False, lang=lang)
            ocr_seconds = time.time() - t0
        t0 = time.time()
        errors: list = []
        fixed, fixes = spell_correct.correct_text(text, errors=errors)
        spell_seconds = time.time() - t0
        for err in errors:
            print(f"[{engine_id}] {case['name']}: bỏ qua dòng – {err}", flush=True)
        results[case["name"]] = {
            "text": fixed,
            "seconds": round(ocr_seconds + spell_seconds, 2),
            "spell_seconds": round(spell_seconds, 2),
            "fixes": [f.to_dict() for f in fixes],
        }
        (out_dir / f"{case['name']}.txt").write_text(fixed, encoding="utf-8")
        result_file.write_text(json.dumps(results, ensure_ascii=False, indent=1), encoding="utf-8")
        s0, s1 = score(case["truth"], text), score(case["truth"], fixed)
        n_ok = sum(f.applied for f in fixes)
        print(f"[{engine_id}] {case['name']}: WER {s0['wer']:.1%} -> {s1['wer']:.1%}  "
              f"CER {s0['cer']:.1%} -> {s1['cer']:.1%}  sửa {n_ok}, cần xem {len(fixes) - n_ok}  "
              f"{spell_seconds:.1f}s", flush=True)
    spell_correct.shutdown()


# ----------------------------------------------------------------------------
# Báo cáo
# ----------------------------------------------------------------------------
def pct(x) -> str:
    return "–" if x is None else f"{x * 100:.1f}%".replace(".", ",")


def secs(x) -> str:
    return "–" if x is None else f"{x:.1f}".replace(".", ",") + " s"


def build_report(cases: list[dict]):
    data = {}
    for eid in ENGINES:
        f = RESULTS_DIR / f"{eid}.json"
        if f.exists():
            data[eid] = json.loads(f.read_text(encoding="utf-8"))
    if not data:
        print("Chưa có kết quả nào.")
        return
    if "tesseract_ft" in data:   # tên cột theo model fine-tune đã chấm
        ENGINES["tesseract_ft"] = f"Tesseract 5 ({data['tesseract_ft'].get('_model', 'vie_ft')}, fine-tune)"
    if "tesseract_ft_ct" in data:
        ENGINES["tesseract_ft_ct"] = (f"Tesseract 5 ({data['tesseract_ft_ct'].get('_model', 'vie_ft')}, fine-tune)"
                                      " + sửa chính tả AI")
    scores = {eid: {c["name"]: score(c["truth"], res[c["name"]]["text"]) for c in cases if c["name"] in res}
              for eid, res in data.items()}

    def mean(eid, key, names):
        vals = [scores[eid][n][key] for n in names if n in scores[eid]]
        return sum(vals) / len(vals) if vals else None

    def median(eid, key, names):
        vals = sorted(scores[eid][n][key] for n in names if n in scores[eid])
        if not vals:
            return None
        mid = len(vals) // 2
        return vals[mid] if len(vals) % 2 else (vals[mid - 1] + vals[mid]) / 2

    def count(eid, pred):
        return sum(1 for n in all_names if n in scores[eid] and pred(scores[eid][n]))

    def mean_time(eid, names):
        vals = [data[eid][n]["seconds"] for n in names if n in data[eid]]
        return sum(vals) / len(vals) if vals else None

    main = [e for e in ("tesseract", "tesseract_ct", "tesseract_ft", "tesseract_ft_ct", "vintern") if e in data]
    all_names = [c["name"] for c in cases]
    groups: dict[str, list[str]] = {}
    for c in cases:
        groups.setdefault(c["group"], []).append(c["name"])

    out = ["# Kết quả đo OCR tiếng Việt", ""]
    out.append(f"Đo ngày {time.strftime('%d/%m/%Y')} trên máy này (chỉ CPU), {len(cases)} ảnh thử trong `benchmark/data/`.")
    out.append("Thước đo là tỉ lệ lỗi, **càng thấp càng tốt**: CER tính theo ký tự, WER tính theo từ. "
               "Khác biệt về xuống dòng và ký hiệu markdown không bị tính là lỗi.")
    out += ["", "## Tổng hợp", ""]
    head = "| Nhóm ảnh | Số ảnh |" + "".join(f" {ENGINES[e]} – CER | WER |" for e in main)
    out.append(head)
    out.append("|---|---:|" + "---:|---:|" * len(main))
    for gname, names in list(groups.items()) + [("**Tất cả**", all_names)]:
        row = f"| {gname} | {len(names)} |"
        for e in main:
            row += f" {pct(mean(e, 'cer', names))} | {pct(mean(e, 'wer', names))} |"
        out.append(row)
    out.append("")
    out.append("| | " + " | ".join(ENGINES[e] for e in main) + " |")
    out.append("|---|" + "---:|" * len(main))
    out.append("| CER trung vị (ảnh điển hình) | " + " | ".join(pct(median(e, "cer", all_names)) for e in main) + " |")
    out.append("| Số ảnh đúng hoàn toàn (CER 0%) | " + " | ".join(f"{count(e, lambda s: s['cer'] == 0)}/{len(all_names)}" for e in main) + " |")
    out.append("| Số ảnh bị bỏ sót trên 5% nội dung | " + " | ".join(f"{count(e, lambda s: s['ti_le_do_dai'] < 0.95)}/{len(all_names)}" for e in main) + " |")
    out.append("| CER nếu bỏ qua dấu thanh/dấu mũ | " + " | ".join(pct(mean(e, "cer_khong_dau", all_names)) for e in main) + " |")
    out.append("| CER nếu không phân biệt hoa/thường | " + " | ".join(pct(mean(e, "cer_khong_hoa_thuong", all_names)) for e in main) + " |")
    out.append("| Thời gian trung bình mỗi ảnh | " + " | ".join(secs(mean_time(e, all_names)) for e in main) + " |")

    out += ["", "## Chi tiết từng ảnh", ""]
    out.append("Cột *Độ dài* = số ký tự model trả về so với đáp án; thấp hơn 100% nhiều nghĩa là model bỏ sót chữ.")
    out.append("")
    out.append("| Ảnh | Mô tả |" + "".join(f" {ENGINES[e]} – CER | WER | Độ dài | Thời gian |" for e in main))
    out.append("|---|---|" + "---:|---:|---:|---:|" * len(main))
    for c in cases:
        row = f"| `{c['name']}` | {c['desc']} |"
        for e in main:
            s = scores[e].get(c["name"])
            t = data[e].get(c["name"], {}).get("seconds")
            row += (f" {pct(s['cer'] if s else None)} | {pct(s['wer'] if s else None)} | "
                    f"{pct(s['ti_le_do_dai'] if s else None)} | {secs(t)} |")
        out.append(row)

    if "vintern12" in data and "vintern" in data:
        out += ["", "## Vintern: 6 ô so với 12 ô (độ chi tiết ảnh)", "",
                "Model tự chọn lưới ô theo tỉ lệ khung hình, nên mức 12 ô không phải lúc nào cũng dùng nhiều ô hơn. "
                "Trang A4 dọc (`10_a4_day_chu`) được chia 2×3 ô ở cả hai mức, kết quả giống hệt nhau.", ""]
        out.append("| Ảnh | 6 ô – CER | WER | Thời gian | 12 ô – CER | WER | Thời gian |")
        out.append("|---|---:|---:|---:|---:|---:|---:|")
        for c in cases:
            n = c["name"]
            if n not in scores["vintern12"]:
                continue
            a, b = scores["vintern"].get(n), scores["vintern12"][n]
            out.append(f"| `{n}` | {pct(a['cer'] if a else None)} | {pct(a['wer'] if a else None)} | "
                       f"{secs(data['vintern'].get(n, {}).get('seconds'))} | {pct(b['cer'])} | {pct(b['wer'])} | "
                       f"{secs(data['vintern12'][n]['seconds'])} |")

    for eid in ("tesseract_ct", "tesseract_ft_ct"):
        if eid not in data:
            continue
        rows = [(n, f) for n in all_names for f in data[eid].get(n, {}).get("fixes", [])]
        applied = [(n, f) for n, f in rows if f["applied"]]
        out += ["", f"## Sửa chính tả sau OCR – {ENGINES[eid]}", "",
                f"ChinhtaAI tự sửa **{len(applied)}** chỗ và đánh dấu **{len(rows) - len(applied)}** chỗ cần xem lại "
                f"trên {len(all_names)} ảnh. Các chỗ đã tự sửa (chữ OCR đọc → chữ đã sửa):", ""]
        out.append("| Ảnh | OCR đọc | Đã sửa thành |")
        out.append("|---|---|---|")
        for n, f in applied:
            out.append(f"| `{n}` | {f['wrong']} | {f['right']} |")
        review = [(n, f) for n, f in rows if not f["applied"]]
        if review:
            out += ["", "Chỗ chỉ đánh dấu (không sửa):", "", "| Ảnh | Chữ trong văn bản | Gợi ý | Loại |", "|---|---|---|---|"]
            for n, f in review:
                out.append(f"| `{n}` | {f['wrong']} | {f['right']} | {f['category']} |")

    out += ["", "## Cách đọc và giới hạn", "",
            "- Ảnh thử do máy vẽ từ phông chữ rồi làm xấu nhân tạo (mờ, nhiễu, nghiêng, nén). "
            "Tài liệu scan thật, chữ viết tay, con dấu đè lên chữ **chưa có** trong bộ này.",
            "- Vintern chạy đúng cấu hình mặc định của app: chế độ Nhanh, prompt chép nguyên văn. Tesseract: bố cục Tự động, không nối dòng.",
            *(["- Cột fine-tune: 12/14 ảnh thử dùng phông Times New Roman hoặc Arial. Model fine-tune bằng ảnh sinh từ "
               "hai phông này (như `vie_ft`) sẽ có điểm ở các ảnh đó đẹp hơn thực tế. `03_tahoma_nho` (Tahoma) và "
               "`05_courier` (Courier New) là hai ảnh dùng phông khác, cho biết model có bị kém đi ở phông lạ không."]
              if "tesseract_ft" in data else []),
            "- Văn bản từng model trả về nằm trong `benchmark/results/outputs/` để đối chiếu với đáp án `.txt` trong `benchmark/data/`.",
            "- Thêm tài liệu của bạn: bỏ cặp `ten.png` + `ten.txt` (đáp án gõ tay) vào `benchmark/data/` rồi chạy lại `run_benchmark.py`.",
            ""]
    REPORT.write_text("\n".join(out), encoding="utf-8")
    print("Da ghi", REPORT)


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:  # noqa: BLE001
        pass
    ap = argparse.ArgumentParser()
    ap.add_argument("--engines", nargs="+", choices=list(ENGINES))
    ap.add_argument("--ft-model", default="vie_ft",
                    help="tên model fine-tune trong models/tessdata_best chấm ở cột tesseract_ft (mặc định vie_ft)")
    ap.add_argument("--report-only", action="store_true")
    ap.add_argument("--fresh", action="store_true", help="bỏ kết quả cũ, chạy lại từ đầu")
    args = ap.parse_args()
    global FT_MODEL
    FT_MODEL = args.ft_model
    has_ft = (ROOT / "models" / "tessdata_best" / f"{FT_MODEL}.traineddata").is_file()
    if args.engines is None:   # mặc định không chạy cột sửa chính tả (cần ChinhtaAI, chọn bằng --engines)
        args.engines = [e for e in ENGINES if (e != "tesseract_ft" or has_ft) and not e.endswith("_ct")]
    elif "tesseract_ft" in args.engines and not has_ft and not args.report_only:
        sys.exit(f"Không có models/tessdata_best/{FT_MODEL}.traineddata - xuất model bằng finetune\\ft.py export trước.")
    cases = load_cases()
    if not cases:
        sys.exit("Chưa có dữ liệu: chạy benchmark\\make_dataset.py trước.")
    if not args.report_only:
        for eid in args.engines:
            (run_spell_engine if eid.endswith("_ct") else run_engine)(eid, cases, args.fresh)
    build_report(cases)


if __name__ == "__main__":
    main()
