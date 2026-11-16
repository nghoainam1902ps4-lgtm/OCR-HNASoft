"""Đợt rà nhãn 2: quy tắc chắc chắn (đã xem ảnh) + gợi ý từ sugg.tsv đã duyệt -> act2_<ds>.tsv"""
import glob, re, unicodedata
from collections import Counter, defaultdict
from pathlib import Path
S = Path(__file__).parent
RULES = [
 ("Túi ro","rủi ro"),("Tủi ro","rủi ro"),("loại 1, loại II","loại I, loại II"),("luật cắm","luật cấm"),
 ("ôn định","ổn định"),("Đôi Mật","Đổi Mật"),("nhu câu","nhu cầu"),("khâu đăng","khẩu đăng"),
 ("thông nhất","thống nhất"),("cải tiền","cải tiến"),("Kiều hồi","Kiều hối"),("kiều hồi","kiều hối"),
 ("tối để 10","tối đa 10"),("giám. sát","giám sát"),("hoàn nợ có","khoản nợ có"),("yết đinh","quyết định"),
 ("và hoặc","và/hoặc"),("vả","và"),("SỐ tiền 1hụ hướng","số tiền thụ hưởng"),("xây dựng. chỉnh","xây dựng, chỉnh"),
 ("sê rỉ","sê ri"),("Băng việc","Bằng việc"),("đễ","dễ"),("webtites","websites"),("connectiong","connecting"),
 ("investigafion","investigation"),("notffication","notification"),("regulationis","regulations"),
 ("Transaclion","Transaction"),("customer'may","customers may"),("wwwv","www"),("thựchiện","thực hiện"),
 ("đóvà","đó và"),("théo","theo"),("tỉính","tỉnh"),("Đồối","Đối"),("điết","tiết"),("øïá","giá"),
 ("Agribenk","Agribank"),("Agribahk","Agribank"),("Agpbank","Agribank"),("hêt","hết"),("khân cấp","khẩn cấp"),
 ("nghiêp","nghiệp"),("ngoạt","ngoại"),("ngôài","ngoài"),("qước","nước"),("dơn vị","đơn vị"),
 ("qu ền","quyền"),("Giấy ï ủy","Giấy ủy"),("động Ï kinh","động kinh"),("websitc","website"),
 ("c-Commerce","e-Commerce"),("committment","commitment"),("HI.ĐTV","HĐTV"),("đếf","đến"),("tài ứợ","tài trợ"),
 ("T7-NHNN ngày 29/0/2017 của Ngân Lhàng","TT-NHNN ngày 29/9/2017 của Ngân hàng"),("vẻ Việc","về việc"),
 ("cỏ thực sự","có thực sự"),("kip thời","kịp thời"),("thực ‡ế","thực tế"),("glao","giao"),("Vêu","Yêu"),
 ("vêu cầu","yêu cầu"),("vêu tố","yếu tố"),("chứng ¡ từ","chứng từ"),("chỉ trả kiều","chi trả kiều"),("SỐ dư tải khoản","số dư tài khoản"),("luật cầm","luật cấm"),("cầm nang","cẩm nang"),("ngoài tâm kiểm soát","ngoài tầm kiểm soát"),("chỉ tiết","chi tiết"),("giám, sát","giám sát"),("vay đề thanh toán","vay để thanh toán"),("thauajn","thuận"),("fhực","thực"),("fhanh","thanh"),("inh doanh","kinh doanh"),("kimh","kinh"),
 ("chhận","nhận"),("gôm","gồm"),("hiều là","hiểu là"),("vaa","vay"),("tn:","tin:"),("phạnf","phạm"),
 ("đũan","quan"),("eó","có"),("ÿà","và"),("kngười","người"),("mắất","mất"),("NHÁẮT","NHẤT"),
 ("TQTK","TGTK"),("TỢTK","TGTK"),("mục đính","mục đích"),("văn bản giây","văn bản giấy"),("Chính Phủ","Chính phủ"),
]
LIT = [("QĐÐ","QĐ"),("NHÐDT","NHĐT"),("NHÐT","NHĐT"),("Ð","Đ"),("The ƒorm oƒ","The forms of"),("ƒ","f"),
       ("¡","i"),("Agribank`s","Agribank’s"),("customer 's","customer’s")]
RX = [(r"^(\d+(?:\.\d+)?), (?=\D)", r"\1. "), (r"hàng\. :$", "hàng.")]
B, E = r"(?<![\wÀ-ỹ])", r"(?![\wÀ-ỹ])"
pats = [(re.compile(B + re.escape(a) + (E if a[-1].isalnum() else "")), b, a) for a, b in RULES]
# sửa theo gợi ý (sugg.tsv) đã duyệt: id -> thay thế
ACC = {1,2,3,6,7,8,15,17,19,20,21,24,25,28,29,30,31,34,35,36,37,39,52,55,56,57,61,66,67,69,70}
SPEC = {}
for l in (S / "sugg.tsv").read_text(encoding="utf-8").split("\n"):
    i, ds, png, G, O, why, ctx = l.split("\t")
    if int(i) in ACC:
        SPEC.setdefault((ds, png), []).append((G, O))
used = Counter(); acts = defaultdict(list); show = []
for f in sorted(glob.glob(r"E:\ProjectWeb\OCR VINTERN\finetune\data\agribank*\*.gt.txt")):
    p = Path(f); ds = p.parent.name; png = p.name[:-7] + ".png"
    t = unicodedata.normalize("NFC", p.read_text(encoding="utf-8").strip()); n = t
    for (G, O) in SPEC.get((ds, png), []):
        ws = n.split(" "); k = ws.index(G); ws[k] = O; n = " ".join(ws); used["sugg"] += 1
    for rx, b, a in pats:
        n, c = rx.subn(b, n); used[a] += c
    for a, b in LIT:
        c = n.count(a); n = n.replace(a, b); used[a] += c
    for a, b in RX:
        n, c = re.subn(a, b, n); used[a] += c
    if n != t:
        acts[ds].append(f"SUA\t{png}\t{n}"); show.append(f"{ds}\t{t}\n\t{n}")
for ds, rows in acts.items():
    (S / f"act2_{ds}.tsv").write_text("\n".join(rows) + "\n", encoding="utf-8")
(S / "act2_show.txt").write_text("\n".join(show), encoding="utf-8")
print({k: len(v) for k, v in acts.items()}, sum(len(v) for v in acts.values()), "dong")
print(", ".join(f"{k}:{v}" for k, v in used.most_common() if v))
print("quy tac khong dung:", [a for a, b in RULES if not used[a]])
