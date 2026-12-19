// Màn hình «Cài đặt mẫu thể thức» của giao diện web (bản Python và OCR-TiengViet.exe --web). Mọi ô cài đặt dựng theo «truong» và
// «bo_cuc» trong kieu_van_ban/kieu_co_san.json, giống màn hình của app OCR .NET và add-in Word (dotnet/KieuUI/KieuEditor.cs).
// Sửa luật ở đây thì sửa cả HopChuan.cs / KieuVanBan.cs rồi chạy kiem_tra_dong_bo.py.
(function (root) {
  "use strict";

  // ---------------------------------------------------------------- luật dùng chung (kiểm được bằng Node.js)
  const num2 = (n) => String(Math.round(n * 100) / 100);

  /** «Single», «1.15 lines», «Exactly 20pt»; null nếu không hiểu. */
  function gianDong(value) {
    const s = String(value ?? "").trim();
    if (s.toLowerCase() === "single") return "Single";
    const m = /^(?:(exactly)\s*)?([0-9]+(?:[.,][0-9]+)?)\s*(pt|lines?)?$/i.exec(s);
    if (!m) return null;
    let n = parseFloat(m[2].replace(",", "."));
    if (m[1] || (m[3] || "").toLowerCase() === "pt") return `Exactly ${num2(Math.min(Math.max(n, 6), 72))}pt`;
    n = Math.min(Math.max(n, 0.5), 5);
    return Math.abs(n - 1) < 0.005 ? "Single" : `${num2(n)} lines`;
  }

  /** So với giới hạn hợp chuẩn: {sua: {mã: giá trị nên dùng}, loi: [mô tả]} – cùng luật với HopChuan.Check (C#). */
  function kiemChuan(info, k) {
    const sua = {}, loi = [], std = info.chuan.theo_goc[k.goc];
    if (!std) return { sua, loi };
    const ten = Object.fromEntries(info.truong.map((f) => [f.ma, f.nhan]));
    const hien = (v) => v === true ? "có" : v === false ? "không" : typeof v === "number" ? num2(v) : `«${v ?? ""}»`;
    const bo = (ma) => { delete sua[ma]; const i = loi.findIndex((x) => x.startsWith(`${ten[ma] || ma}: `)); if (i >= 0) loi.splice(i, 1); };
    const bad = (ma, v) => { bo(ma); sua[ma] = v; loi.push(`${ten[ma] || ma}: ${hien(k[ma])} → ${hien(v)}`); };
    let kho = k.kho_giay;
    if (!std.kho_giay.includes(kho) || (kho === "A3" && k.huong_giay !== "ngang")) { bad("kho_giay", "A4"); kho = "A4"; }
    const a5 = kho === "A5" ? std.khoang_a5 || {} : {};
    const bang = std.bang || {};
    for (const [ma, r0] of Object.entries(std.khoang)) {
      if (ma === "tieu_ngu_co" && bang.co_tieu_ngu === false && k.co_tieu_ngu === false) continue;
      const [lo, hi] = a5[ma] || r0, x = k[ma];
      if (typeof x !== "number" || x < lo - 0.01 || x > hi + 0.01) bad(ma, typeof x === "number" ? Math.min(Math.max(x, lo), hi) : lo);
    }
    for (const [dau, gt, theo] of std.di_cung || []) {          // vd Quốc hiệu 12 thì Tiêu ngữ 13, ngày tháng 13
      if (!(Math.abs((dau in sua ? sua[dau] : k[dau]) - gt) <= 0.01)) continue;
      for (const [ma, v] of Object.entries(theo)) { bo(ma); if (!(Math.abs(k[ma] - v) <= 0.01)) bad(ma, v); }
    }
    for (const [ma, v] of Object.entries(bang)) {
      const x = typeof v === "string" ? String(k[ma] ?? "").trim() : k[ma];
      if (ma === "phong_chu" ? x.toLowerCase() !== v.toLowerCase() : x !== v) bad(ma, v);
    }
    for (const [ma, ds] of Object.entries(std.trong || {})) if (!ds.includes(k[ma])) bad(ma, ds[0]);
    const g = gianDong(k.gian_dong);
    let dung = g || "1.15 lines";
    if (g && g !== "Single") {
      const exact = g.startsWith("Exactly"), n = parseFloat(/[0-9.]+/.exec(g)[0]), [lo, hi] = info.chuan[exact ? "gian_pt" : "gian_lan"];
      if (n < lo - 0.001 || n > hi + 0.001)
        dung = exact ? `Exactly ${num2(Math.min(Math.max(n, lo), hi))}pt` : `${num2(Math.min(Math.max(n, info.chuan.gian_lan_toi_thieu_khi_sua), hi))} lines`;
    }
    if (dung !== g) bad("gian_dong", dung);
    return { sua, loi };
  }

  /** Từ khóa nhận biết: bỏ dấu, in hoa – như norm() trong kieu_van_ban.py. */
  const chuanTuKhoa = (s) => s.normalize("NFD").replace(/\p{Mn}/gu, "").replace(/đ/g, "d").replace(/Đ/g, "D").toUpperCase().replace(/[^A-Z0-9]+/g, " ").trim();

  if (typeof module !== "undefined" && module.exports) { module.exports = { gianDong, kiemChuan, chuanTuKhoa }; return; }

  // ---------------------------------------------------------------- giao diện
  const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };
  const copy = (o) => JSON.parse(JSON.stringify(o));
  const dauVet = (k) => JSON.stringify(Object.keys(k).filter((x) => x !== "da_sua").sort().map((x) => [x, k[x]]));
  const maMoi = () => "tu_tao_" + Array.from(crypto.getRandomValues(new Uint8Array(4)), (b) => b.toString(16).padStart(2, "0")).join("");

  class KieuUI {
    /** goi(body): gọi /api/kieu-van-ban, trả về info. khiLuu(info): sau khi lưu. */
    constructor(goi, khiLuu) {
      this.goi = goi; this.khiLuu = khiLuu;
      const d = this.dlg = el("dialog", "kieu-dlg");
      d.innerHTML = `
        <div class="k-head"><span class="k-tile"><svg viewBox="0 0 16 16" width="16" height="16"><path fill="#fff" d="M1 2.5h7v2H1zM12 2.5h3v2h-3zM8.5 1h3v5h-3zM1 11.5h3v2H1zM8 11.5h7v2H8zM4.5 10h3v5h-3z"/></svg></span>
          <div><h2>CÀI ĐẶT MẪU THỂ THỨC</h2><p>Quy chuẩn văn bản cho Word căn chỉnh – dùng chung với add-in Word</p></div><button type="button" class="k-x" title="Đóng">✕</button></div>
        <div class="k-body"><div class="k-left"><div class="k-leftbtns"><button type="button" class="k-btn primary k-add">＋ Thêm quy chuẩn</button>
            <button type="button" class="k-btn k-del" aria-label="Xóa quy chuẩn"><svg viewBox="0 0 16 16" width="14" height="14"><path fill="#EF4444" d="M3 4.5h10L12.2 15H3.8zM6 .8h4v1h4v1.6H2V1.8h4z"/></svg></button></div>
            <div class="k-list" role="listbox" aria-label="Quy chuẩn"></div></div><div class="k-cards"></div></div>
        <div class="k-foot"><button type="button" class="k-btn k-reset" title="Trả các quy chuẩn có sẵn về giá trị chuẩn; quy chuẩn tự tạo giữ nguyên">Khôi phục mặc định</button>
          <button type="button" class="k-btn red k-export">Xuất cài đặt (.json)</button><button type="button" class="k-btn red k-import">Nhập cài đặt (.json)</button>
          <span class="k-status" role="status"></span><button type="button" class="k-btn primary k-save">Lưu cài đặt</button><button type="button" class="k-btn k-close">Đóng</button>
          <input type="file" accept=".json,application/json" hidden></div>`;
      document.body.append(d);
      const q = (s) => d.querySelector(s);
      this.list = q(".k-list"); this.cards = q(".k-cards"); this.del = q(".k-del"); this.status = q(".k-status"); this.file = q("input[type=file]");
      q(".k-x").onclick = q(".k-close").onclick = () => this.dong();
      d.addEventListener("cancel", (e) => { e.preventDefault(); this.dong(); });
      q(".k-add").onclick = () => this.them();
      this.del.onclick = () => this.xoa();
      q(".k-save").onclick = () => this.luu();
      q(".k-reset").onclick = () => this.macDinh();
      q(".k-export").onclick = () => this.xuat();
      q(".k-import").onclick = () => this.file.click();
      this.file.onchange = () => this.nhap();
    }

    noi(text) { this.status.textContent = text; this.status.title = text; }

    async mo(id) {
      this.nap(await this.goi(), id);
      this.noi("Cấu hình dùng chung với add-in Word HNA Văn bản.");
      if (!this.dlg.open) this.dlg.showModal();
    }

    nap(info, id) {
      this.info = info;
      this.kieu = info.kieu.map(copy);
      this.goc = new Map(this.kieu.map((k) => [k.id, dauVet(k)]));
      this.duPhong = this.duPhongCu = info.du_phong;
      if (!this.cards.childElementCount) this.dungThe();
      this.chon(this.kieu.find((k) => k.id === id) || this.kieu[0]);
    }

    thayDoi() {
      const luu = this.kieu.filter((k) => this.goc.get(k.id) !== dauVet(k)), xoa = [...this.goc.keys()].filter((id) => !this.kieu.some((k) => k.id === id)), req = {};
      if (luu.length) req.luu = luu;
      if (xoa.length) req.xoa = xoa;
      if (this.duPhong !== this.duPhongCu) req.du_phong = this.duPhong;
      return Object.keys(req).length ? req : null;
    }

    async luu() {
      try {
        const req = this.thayDoi(), id = this.cur.id;
        if (req) { const info = await this.goi(req); this.nap(info, id); this.khiLuu(info); }
        this.noi("Đã lưu. Lần tải «Word căn chỉnh» sau và add-in Word dùng ngay cấu hình này.");
        return true;
      } catch (e) { this.noi("Không lưu được: " + e.message); return false; }
    }

    dong() {
      if (this.thayDoi() && !confirm("Các thay đổi chưa được lưu. Đóng và bỏ các thay đổi?")) return;
      this.dlg.close();
    }

    chuan(goc) { return this.info.goc.find((k) => k.id === goc) || this.info.goc[0]; }

    // ---------- danh sách
    veDanhSach() {
      this.list.replaceChildren(...this.kieu.map((k) => {
        const b = el("button", "k-item" + (k === this.cur ? " on" : ""));
        b.type = "button"; b.title = k.ten; b.setAttribute("role", "option"); b.setAttribute("aria-selected", k === this.cur);
        b.append(el("b", "", k.ten), el("small", "", k.nguon));
        b.onclick = () => this.chon(k);
        return b;
      }));
      this.veDuPhong?.();
    }

    chon(k) {
      this.cur = k;
      this.del.disabled = k.co_san;
      this.del.title = k.co_san ? "Quy chuẩn có sẵn không xóa được; bấm «Khôi phục thông số chuẩn» để bỏ chỉnh sửa" : "Xóa quy chuẩn đang chọn";
      this.veDanhSach();
      this.veHet();
    }

    themVao(k, loi) {
      Object.assign(k, { id: maMoi(), co_san: false, da_sua: false, nhan_biet: [] });
      this.kieu.push(k);
      this.chon(k);
      this.list.lastElementChild.scrollIntoView({ block: "nearest" });
      this.cards.scrollTop = 0;
      this.noi(loi);
    }
    them() {
      this.themVao(Object.assign(copy(this.chuan(this.cur.goc)), { ten: "Quy chuẩn mới " + (this.kieu.filter((k) => !k.co_san).length + 1), nguon: "" }),
        "Đã thêm quy chuẩn mới – đặt tên, chỉnh thông số rồi bấm «Lưu cài đặt».");
    }
    nhanBan() { this.themVao(Object.assign(copy(this.cur), { ten: this.cur.ten + " (Tùy chỉnh)" }), "Đã tạo bản sao – chỉnh thông số rồi bấm «Lưu cài đặt»."); }
    xoa() {
      const i = this.kieu.indexOf(this.cur), ten = this.cur.ten;
      if (this.cur.co_san) return;
      if (this.duPhong === this.cur.id) this.duPhong = this.info.goc[0].id;
      this.kieu.splice(i, 1);
      this.chon(this.kieu[Math.max(0, i - 1)]);
      this.noi(`Đã bỏ «${ten}». Bấm «Lưu cài đặt» để xóa hẳn.`);
    }

    /** Nạp giá trị chuẩn của loại hình goc; giữ tên, mô tả, từ khóa của quy chuẩn tự tạo. */
    napChuan(goc) {
      const ca = this.cur.co_san && this.cur.id === goc;
      for (const [ma, v] of Object.entries(copy(this.chuan(goc))))
        if (ma !== "id" && ma !== "co_san" && (ca || !["ten", "nguon", "nhan_biet"].includes(ma))) this.cur[ma] = v;
      this.veHet(); this.veDanhSach();
    }

    hopChuan() {
      const { sua } = kiemChuan(this.info, this.cur), n = Object.keys(sua).length;
      Object.assign(this.cur, sua);
      this.veHet();
      this.noi(n ? `Đã đưa ${n} thông số về đúng giới hạn quy định.` : "Quy chuẩn này đã hợp chuẩn.");
    }

    macDinh() {
      if (!confirm("Trả các quy chuẩn có sẵn về giá trị chuẩn?\nQuy chuẩn tự tạo giữ nguyên.")) return;
      const id = this.cur.id;
      this.kieu = this.kieu.map((k) => k.co_san ? Object.assign(copy(this.chuan(k.id)), { da_sua: false }) : k);
      this.chon(this.kieu.find((k) => k.id === id));
      this.noi("Đã nạp lại các quy chuẩn có sẵn. Bấm «Lưu cài đặt» để áp dụng.");
    }

    xuat() {
      const data = { ghi_chu: "Cấu hình thể thức HNA Soft (OCR tiếng Việt và add-in Word HNA Văn bản)", phien_ban: 3, du_phong: this.duPhong, kieu: this.kieu };
      const a = el("a");
      a.href = URL.createObjectURL(new Blob([JSON.stringify(data, null, 1)], { type: "application/json" }));
      a.download = "HNA_cai_dat_the_thuc.json";
      a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 10000);
      this.noi("Đã xuất " + a.download);
    }

    async nhap() {
      try {
        const f = this.file.files[0];
        if (!f) return;
        const data = JSON.parse((await f.text()).replace(/^\uFEFF/, "")), items = (data.kieu || []).filter((k) => k && typeof k === "object");
        if (!items.length) throw new Error("tệp không có quy chuẩn thể thức nào");
        let cuoi;
        for (const k of items) {                       // thiếu thông số nào thì lấy theo quy chuẩn gốc; máy chủ kiểm tra lại khi lưu
          const id = k.id || maMoi(), coSan = this.info.goc.some((g) => g.id === id);
          const goc = this.info.goc.some((g) => g.id === k.goc) ? k.goc : coSan ? id : "nd30";
          cuoi = Object.assign(copy(this.chuan(goc)), k, { id, goc, co_san: coSan });
          const i = this.kieu.findIndex((x) => x.id === id);
          if (i >= 0) this.kieu[i] = cuoi; else this.kieu.push(cuoi);
        }
        if (this.kieu.some((k) => k.id === data.du_phong)) this.duPhong = data.du_phong;
        this.chon(cuoi);
        this.noi(`Đã nạp ${items.length} quy chuẩn. Bấm «Lưu cài đặt» để áp dụng.`);
      } catch (e) { this.noi("Không nhập được: " + e.message); }
      finally { this.file.value = ""; }
    }

    // ---------- các thẻ theo bo_cuc
    veHet() { this.ve.forEach((f) => f()); this.sauKhiDoi(); }

    sauKhiDoi() {
      this.khoa.forEach(([ma, e]) => { e.disabled = !this.cur[ma]; });
      const { loi } = kiemChuan(this.info, this.cur);
      this.ktr.textContent = loi.length ? `⚠ ${loi.length} thông số ngoài quy định: ${loi.slice(0, 6).join("; ")}${loi.length > 6 ? "; …" : ""}` : "✓ Hợp chuẩn quy định thể thức hiện hành";
      this.ktr.className = loi.length ? "k-chk warn" : "k-chk";
      this.huongDan.textContent = this.info.chuan.theo_goc[this.cur.goc].huong_dan;
    }

    dat(ma, v) { this.cur[ma] = v; this.sauKhiDoi(); if (ma === "ten" || ma === "nguon") this.veDanhSach(); }

    nut(text, cls, fn, title) { const b = el("button", cls, text); b.type = "button"; b.onclick = fn; if (title) b.title = title; return b; }

    dungThe() {
      this.ve = []; this.khoa = [];
      for (const c of this.info.bo_cuc) {
        const card = el("section", "k-card" + (c.nua ? " half" : "")), head = el("div", "k-title");
        head.append(el("h3", "", c.tieu_de));
        if (c.khoi_phuc) head.append(this.nut("↺ Khôi phục thông số chuẩn", "k-link", () => { this.napChuan(this.cur.goc); this.noi(`Đã nạp lại giá trị chuẩn cho «${this.cur.ten}».`); }, "Nạp bộ thông số chuẩn theo loại hình thể thức đang chọn"));
        card.append(head);
        this.hang(card, c.hang);
        this.cards.append(card);
      }
    }

    hang(into, rows) {
      for (const r of rows) {
        if (r.hop_chuan) { into.append(this.oHopChuan()); continue; }
        if (r.du_phong) { into.append(this.oDuPhong()); continue; }
        const g = el("fieldset", "k-row");
        g.style.setProperty("--cot", r.cot.map((w) => typeof w === "number" ? w + "px" : w === "auto" ? "auto" : "minmax(0, 1fr)").join(" "));
        g.append(...r.o.map((o) => this.o(o)));
        if (r.khi) this.khoa.push([r.khi, g]);
        into.append(g);
      }
    }

    o(item) {
      if (item.khung) {
        const b = el("div", "k-box");
        b.append(el("div", "k-boxtitle" + (item.do ? " red" : ""), item.khung));
        this.hang(b, item.hang);
        return b;
      }
      const c = el("div", "k-cell" + (item.bat ? " checks" : "") + (item.doc ? " col" : ""));
      if (item.bat) {
        if (item.nhan) c.append(el("div", "k-label", item.nhan));
        const w = el("div", "k-checks");
        for (const [ma, text] of item.bat) {
          const l = el("label", "k-check"), i = el("input");
          i.type = "checkbox"; i.dataset.ma = ma; l.title = this.info.truong.find((f) => f.ma === ma).nhan;
          i.onchange = () => this.dat(ma, i.checked);
          this.ve.push(() => { i.checked = this.cur[ma]; });
          l.append(i, el("span", "", text));
          w.append(l);
        }
        c.append(w);
        return c;
      }
      const f = this.info.truong.find((x) => x.ma === item.ma), id = "kf_" + f.ma, l = el("label", "k-label" + (item.do ? " red" : ""), item.nhan);
      l.htmlFor = id;
      c.append(l, this.truong(f, item, id));
      return c;
    }

    truong(f, item, id) {
      const ma = f.ma;
      if (f.loai === "chon" && item.tron) {
        const w = el("div", "k-radios");
        for (const [v, t] of f.chon) {
          const lab = el("label", "k-check"), r = el("input");
          r.type = "radio"; r.name = id; r.onchange = () => this.dat(ma, v);
          this.ve.push(() => { r.checked = this.cur[ma] === v; });
          lab.append(r, el("span", "", t));
          w.append(lab);
        }
        return w;
      }
      if (f.loai === "chon") {
        const s = el("select", "k-input");
        s.id = id; s.dataset.ma = ma;
        s.append(...f.chon.map(([v, t]) => new Option(t, v)));
        s.onchange = () => {
          if (ma !== "goc") return this.dat(ma, s.value);
          this.napChuan(s.value);                        // đổi loại hình gốc: nạp giá trị chuẩn của loại đó
          this.noi(`Đã nạp giá trị chuẩn của «${this.chuan(this.cur.goc).ten}».`);
        };
        this.ve.push(() => { s.value = this.cur[ma]; if (ma === "goc") { s.disabled = this.cur.co_san; s.title = this.cur.co_san ? "Quy chuẩn có sẵn: bấm «Nhân bản» để làm quy chuẩn riêng" : ""; } });
        return s;
      }
      const i = el("input", "k-input"), hien = () => { i.value = f.loai === "ds" ? this.cur[ma].join(", ") : f.loai === "so" ? num2(this.cur[ma]) : this.cur[ma]; i.classList.remove("bad"); };
      i.id = id; i.type = "text"; i.dataset.ma = ma; i.autocomplete = "off"; i.maxLength = f.loai === "ds" ? 1000 : 200;
      if (typeof item.goi_y === "string") i.placeholder = item.goi_y;
      this.ve.push(hien);
      i.onblur = hien;
      if (f.loai === "so") {
        const doc = () => { const x = /^\s*-?\d+([.,]\d+)?\s*$/.test(i.value) ? parseFloat(i.value.replace(",", ".")) : NaN; return x >= f.min && x <= f.max ? Math.round(x * 100) / 100 : null; };
        i.inputMode = "decimal"; i.title = `${f.nhan}: từ ${f.min} đến ${f.max} (phím ↑ ↓ để tăng, giảm)`;
        i.oninput = () => { const x = doc(); i.classList.toggle("bad", x === null); if (x !== null) this.dat(ma, x); };
        i.onkeydown = (e) => {
          if (e.key !== "ArrowUp" && e.key !== "ArrowDown") return;
          e.preventDefault();
          const x = (doc() ?? this.cur[ma]) + (e.key === "ArrowUp" ? f.buoc : -f.buoc);
          i.value = num2(Math.min(Math.max(x, f.min), f.max)); i.oninput(); i.select();
        };
      } else if (f.loai === "gian") i.oninput = () => { const g = gianDong(i.value); i.classList.toggle("bad", !g); if (g) this.dat(ma, g); };
      else if (f.loai === "ds") i.oninput = () => this.dat(ma, i.value.split(",").map(chuanTuKhoa).filter(Boolean));
      else i.oninput = () => { if (f.goi_y && !i.value.trim()) return; this.dat(ma, i.value.trim()); };
      if (!f.goi_y) return i;
      const w = el("div"), dl = el("datalist");              // ô gõ được kèm gợi ý: phông chữ, giãn dòng
      dl.id = id + "_gy"; dl.append(...f.goi_y.map((x) => new Option(x, x)));
      i.setAttribute("list", dl.id);
      w.append(i, dl);
      return w;
    }

    oDuPhong() {
      const c = el("div", "k-cell k-solo"), l = el("label", "k-label", "Không nhận biết được thì dùng:"), s = el("select", "k-input");
      s.id = "kf_du_phong"; l.htmlFor = s.id;
      this.veDuPhong = () => { s.replaceChildren(...this.kieu.map((k) => new Option(k.ten, k.id))); s.value = this.duPhong; };
      s.onchange = () => { this.duPhong = s.value; };
      c.append(l, s);
      return c;
    }

    oHopChuan() {
      const b = el("div", "k-compliance"), top = el("div", "k-ctop"), links = el("div", "k-links");
      this.ktr = el("div", "k-chk"); this.huongDan = el("div", "k-guide");
      links.append(this.nut("Nhân bản", "k-link", () => this.nhanBan(), "Tạo bản sao để tùy biến mà không làm mất mẫu chuẩn"),
        this.nut("✓ Chuẩn hóa hợp chuẩn", "k-link", () => this.hopChuan(), "Đưa mọi thông số vượt ngưỡng về đúng giới hạn quy định"));
      top.append(this.ktr, links);
      b.append(top, this.huongDan);
      return b;
    }
  }

  root.KieuUI = KieuUI;
})(typeof window !== "undefined" ? window : globalThis);
