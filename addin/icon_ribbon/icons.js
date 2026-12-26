// Bộ icon trên ribbon của add-in (kiểu «mỗi nhóm một màu»). Sửa hình ở đây rồi chạy ve_icon.py để vẽ lại các tấm ảnh trong
// addin/src/HnaVB.Addin/icon. Tên là id của nút trong ribbon (Connect.cs); nút dùng chung hình: xem RibbonIcons.cs.
// Lớp nét: m nét chính, a nét nhấn, s nét mờ, t nền nhạt, af/mf tô màu nhấn/chính, w nét trên nền nhấn, g răng bánh xe, at chữ.
const STAR = (x, y, r) => { const k = r * .28; return `M${x} ${y - r}L${x + k} ${y - k}L${x + r} ${y}L${x + k} ${y + k}L${x} ${y + r}L${x - k} ${y + k}L${x - r} ${y}L${x - k} ${y - k}Z`; };
const P = (c, d) => `<path class="${c}" d="${d}"/>`, R = (c, x, y, w, h, r = 0) => `<rect class="${c}" x="${x}" y="${y}" width="${w}" height="${h}" rx="${r}"/>`, O = (c, x, y, r) => `<circle class="${c}" cx="${x}" cy="${y}" r="${r}"/>`;
const TX = (c, x, y, s, t) => `<text class="${c}" x="${x}" y="${y}" font-size="${s}" text-anchor="middle">${t}</text>`;

const GEAR = [0, 45, 90, 135, 180, 225, 270, 315].map((d) => { const a = d * Math.PI / 180, c = Math.cos(a), s = Math.sin(a); return `M${(16 + 8.6 * c).toFixed(2)} ${(16 + 8.6 * s).toFixed(2)}L${(16 + 12 * c).toFixed(2)} ${(16 + 12 * s).toFixed(2)}`; }).join("");

// Nút lớn, lưới 32: id: [nhóm màu, hình]
const LON = {
  btnOpenTaskPane: ["dk", R("t", 19, 6, 9, 20) + R("m", 4, 6, 24, 20, 2) + P("m", "M19 6V26") + P("s", "M8 12H15M8 16H15M8 20H12") + P("a", "M22.5 11H24.5M22.5 16H24.5M22.5 21H24.5")],
  btnHnaOcr: ["ocr", R("t", 9, 7, 14, 18, 1) + P("m", "M4 10V6A2 2 0 0 1 6 4H10M22 4H26A2 2 0 0 1 28 6V10M28 22V26A2 2 0 0 1 26 28H22M10 28H6A2 2 0 0 1 4 26V22") + P("m", "M12 11H20M12 21H17") + P("a", "M4 16H28")],
  mnuQuickInsert: ["tt", P("t", "M6 4H19L24 9V28H6Z") + P("m", "M24 13V9L18 3H8A2 2 0 0 0 6 5V27A2 2 0 0 0 8 29H14") + P("m", "M18 3V9H24") + P("a", "M10 12H14M10 15H12.5") + P("s", "M10 20H16M10 24H14") + O("af", 23, 23, 6.5) + P("w", "M23 20V26M20 23H26")],
  mnuStandardizeText: ["tt", P("m", "M4 6H17M4 13H15M4 20H12M4 27H9") + P("a", "M13 28L22.5 16.5") + P("af", STAR(25, 10, 6)) + P("af", STAR(28, 21, 2.8))],
  btnSpellCheck: ["ct", P("m", "M4 20L10.5 4L17 20M6.4 14.5H14.6") + P("a", "M18 14.5L22 18.5L29 9.5") + P("a", "M4 27Q6 24 8 27T12 27T16 27T20 27T24 27T28 27")],
  btnGenerateQrCode: ["cc", R("t", 4, 4, 9, 9) + R("t", 19, 4, 9, 9) + R("t", 4, 19, 9, 9) + R("m", 4, 4, 9, 9, 1) + R("m", 19, 4, 9, 9, 1) + R("m", 4, 19, 9, 9, 1) + R("mf", 7, 7, 3, 3) + R("mf", 22, 7, 3, 3) + R("mf", 7, 22, 3, 3) + R("af", 18, 18, 4, 4) + R("af", 25, 18, 4, 4) + R("af", 21.5, 21.5, 4, 4) + R("af", 18, 25, 4, 4) + R("af", 25, 25, 4, 4) + R("af", 15, 4, 2, 4) + R("af", 4, 15, 4, 2) + R("af", 15, 11, 2, 6)],
  btnNumberToVnd: ["cc", O("t", 12, 12, 9) + O("m", 12, 12, 9) + TX("at", 12, 17, 14, "₫") + P("a", "M23 8H25A3 3 0 0 1 28 11V17M25 14.5L28 17.5L31 14.5") + P("m", "M14 24H29M14 28.5H23")],
  btnCalcMain: ["cc", R("t", 6, 3, 20, 26, 2) + R("m", 6, 3, 20, 26, 2) + R("af", 10, 7, 12, 5, 1) + P("a", "M11 17H11.1M16 17H16.1M21 17H21.1M11 21H11.1M16 21H16.1M11 25H11.1M16 25H16.1M21 21V25")],
  btnTronMain: ["cc", R("t", 3, 4, 13, 10, 1.5) + R("m", 3, 4, 13, 10, 1.5) + P("m", "M3 9H16M9.5 4V14") + P("a", "M9.5 17.5V22A2 2 0 0 0 11.5 24H15M12.5 21L15.5 24L12.5 27") + R("t", 18.5, 12, 10, 14, 1) + P("m", "M21 9H28A1.5 1.5 0 0 1 29.5 10.5V22") + R("m", 18.5, 12, 8, 16, 1.5) + P("s", "M20.8 17H24.2M20.8 20.5H24.2M20.8 24H24.2")],
  btnPageNum: ["cc", R("t", 6, 3, 20, 26, 2) + R("m", 6, 3, 20, 26, 2) + P("s", "M11 9H21M11 13H21") + TX("at", 16, 25.5, 11, "1") + P("a", "M9.8 22H11.5M20.5 22H22.2")],
  btnDeleteAuditCommentsMain: ["cc", P("t", "M5 6H27V22H14L8 27V22H5Z") + P("m", "M4 7A2 2 0 0 1 6 5H26A2 2 0 0 1 28 7V20A2 2 0 0 1 26 22H14L8 27.5V22H6A2 2 0 0 1 4 20Z") + P("a", "M12.5 10L19.5 17M19.5 10L12.5 17")],
  mnuSystemOps: ["ht", P("g", GEAR) + O("t", 16, 16, 8) + O("m", 16, 16, 8) + O("a", 16, 16, 3)],
  mnuInfoFeedback: ["ht", O("t", 16, 16, 12) + O("m", 16, 16, 12) + O("af", 16, 10, 1.6) + P("a", "M16 15V22.5")],
};

// Mục trong menu, lưới 24
const BOOK = P("t", "M5 3H19V21H5Z") + P("m", "M19 17V3H7A2 2 0 0 0 5 5V19A2 2 0 0 0 7 21H19V17H7A2 2 0 0 0 5 19"), A = P("m", "M2.5 17L7.5 5L12.5 17M4.2 13H10.8");
const NHO = {
  mnuSubAdminAgencies: ["tt", P("a", "M3 9L12 3L21 9Z") + P("m", "M6 10V18M10 10V18M14 10V18M18 10V18M3 21H21")],      // Cơ quan ban hành đã lưu
  mnuSubSpecialMarks: ["tt", P("t", "M12 3L19 6V11C19 16 16 19 12 21C8 19 5 16 5 11V6Z") + P("m", "M12 3L19 6V11C19 16 16 19 12 21C8 19 5 16 5 11V6Z") + P("a", "M12 8V12.5M12 16V16.1")],      // Ký hiệu mật & Khẩn cấp
  mnuSubTitles: ["tt", P("a", "M6 4H18M12 4V12") + P("m", "M4 16H20M7 20.5H17")],      // Tên loại văn bản & Trích yếu
  mnuSubSavedSigners: ["tt", P("a", "M3 15C5 6 9.5 2.5 9.5 7.5S6 15.5 8.5 15.5S12 10 13.5 10S14 14.5 16 14.5S18.5 13 21 13") + P("m", "M3 20.5H21")],      // Mẫu Chữ ký & Nơi nhận
  btnLandscapePage: ["tt", R("t", 2, 6, 20, 13, 1.5) + R("m", 2, 6, 20, 13, 1.5) + P("a", "M12 9.5V15.5M9 12.5H15")],      // Thêm trang ngang
  btnPortraitPage: ["tt", R("t", 5, 2.5, 14, 19, 1.5) + R("m", 5, 2.5, 14, 19, 1.5) + P("a", "M12 9V15M9 12H15")],      // Thêm trang dọc
  btnDeleteBlankPages: ["tt", P("m", "M4 3H20M4 21H20") + P("a", "M12 5V10M9.5 8L12 10.5L14.5 8M12 19V14M9.5 16L12 13.5L14.5 16")],      // Thu gọn trang trống
  btnFormatBlockManagerInInsert: ["tt", P("m", "M3 7H6M12 7H21M3 17H12M18 17H21") + O("a", 9, 7, 2.7) + O("a", 15, 17, 2.7)],      // Cài đặt mẫu thể thức…
  btnStandardizeFontAndPunctuation: ["tt", A + O("af", 16, 16, 1.5) + P("a", "M21 15.5C21 18 20 19.5 18.8 20.5")],      // Chuẩn hóa dấu câu & phông chữ
  btnStandardizeAIText: ["tt", P("m", "M3 5H12M3 11H10M3 17H15M3 22H11") + P("af", STAR(18, 8, 5.5))],      // Chuẩn hóa văn bản (AI / Toàn văn)
  btnConvertOldFontsMenu: ["tt", P("m", "M2 17L6 6L10 17M3.4 13.2H8.6") + P("a", "M13 12H21.5M18 8.5L21.5 12L18 15.5")],      // Chuyển đổi font cũ → Unicode
  btnStandardizeFormula: ["tt", P("m", "M14.5 5H4L10 12L4 19H14.5") + P("a", "M16.5 10L21.5 15M21.5 10L16.5 15")],      // Chuẩn hóa công thức (LaTeX)
  btnPageSetupA4: ["tt", R("t", 4, 2.5, 16, 19, 1) + R("m", 4, 2.5, 16, 19, 1.5) + `<rect class="a" x="8" y="6.5" width="8" height="11" stroke-dasharray="2.2 2.4"/>`],      // Chuẩn hóa lề A4
  btnOpenPageMarginDlg: ["tt", R("t", 4, 2.5, 16, 19, 1) + R("m", 4, 2.5, 16, 19, 1.5) + P("a", "M7.5 12H16.5M10 9.5L7.5 12L10 14.5M14 9.5L16.5 12L14 14.5")],      // Tùy biến lề chi tiết…
  btnCheckFormatMenu: ["tt", P("a", "M2.5 6L4.5 8L8 4M2.5 13L4.5 15L8 11M2.5 20L4.5 22L8 18") + P("m", "M11.5 6H21.5M11.5 13H21.5M11.5 20H18")],      // Rà soát & Chuẩn hóa thể thức…
  btnSpellCheckRun: ["ct", A + P("a", "M13.5 15.5L16.5 18.5L22 11.5")],      // Kiểm tra chính tả AI (Cân bằng)
  btnSpellCheckRunUltra: ["ct", A + O("a", 17, 14.5, 3.6) + P("a", "M19.7 17.2L22.5 20")],      // Kiểm tra chính tả AI (Toàn diện)
  btnSpellAddWord: ["ct", BOOK + P("a", "M12 6.5V13.5M8.5 10H15.5")],      // Thêm từ đúng vào từ điển…
  btnSpellAddWrongWord: ["ct", BOOK + P("a", "M9.3 7.3L14.7 12.7M14.7 7.3L9.3 12.7")],      // Đánh dấu từ sai…
  btnSpellViewDict: ["ct", BOOK + P("a", "M9 13L12 6.5L15 13M10 11H14")],      // Quản lý từ điển chính tả…
  btnCalcExpression: ["cc", R("t", 4.5, 2, 15, 20, 2) + R("m", 4.5, 2, 15, 20, 2) + P("a", "M8 6.5H16M8 12H8.1M12 12H12.1M16 12H16.1M8 17H8.1M12 17H12.1M16 17H16.1")],      // Tính phép tính đang bôi đen
  btnCalcSumColumn: ["cc", P("m", "M3 4H21M3 9H21M3 14H21M12 4V20") + P("a", "M15 20H21M18 17V23")],      // Cộng cột
  btnCalcSumRow: ["cc", P("m", "M4 3V21M9 3V21M14 3V21M4 12H14") + P("a", "M17 12H23M20 9V15")],      // Cộng hàng
  btnCalcProduct: ["cc", P("m", "M3 4H21V20H3ZM9 4V20M15 4V20") + P("a", "M10.5 10.5L13.5 13.5M13.5 10.5L10.5 13.5")],      // Nhân cột
  btnCalcCheck: ["cc", P("a", "M2.5 6L4.5 8L8 4M2.5 13L4.5 15L8 11") + P("m", "M11.5 6H21.5M11.5 13H21.5M4 20H18")],      // Soát lại số trong bảng
  btnCalcQuick: ["cc", R("t", 4.5, 2, 15, 20, 2) + R("m", 4.5, 2, 15, 20, 2) + P("a", "M8 6.5H16M8 12H8.1M12 12H12.1M16 12H16.1M8 17H8.1M12 17H12.1M16 17H16.1")],      // Máy tính nhanh
  mnuTronFields: ["cc", P("m", "M8 4H4V20H8M16 4H20V20H16") + P("a", "M8.5 12H15.5M12 8.5V15.5")],      // Chèn trường
  btnTronRow: ["cc", R("t", 3, 3, 18, 5) + P("m", "M3 3H21V13H3ZM3 8H21M9 3V13M15 3V13") + P("a", "M8.5 18.5H15.5M12 15V22")],      // Thêm hàng mẫu vào bảng
  btnDeleteAuditComments: ["cc", P("t", "M3 4H21V17H11L6 21V17H3Z") + P("m", "M3 5.5A1.5 1.5 0 0 1 4.5 4H19.5A1.5 1.5 0 0 1 21 5.5V15.5A1.5 1.5 0 0 1 19.5 17H11L6 21V17H4.5A1.5 1.5 0 0 1 3 15.5Z") + P("a", "M9.3 7.8L14.7 13.2M14.7 7.8L9.3 13.2")],      // Xóa nhận xét rà soát của HNA
  btnDeleteAllComments: ["cc", P("t", "M6 7H18L17 21H7Z") + P("m", "M3.5 6.5H20.5M9 6.5V3.5H15V6.5M5.5 6.5L6.5 21H17.5L18.5 6.5") + P("a", "M10 11V17M14 11V17")],      // Xóa tất cả nhận xét
  btnFormatBlockManager: ["ht", P("m", "M3 7H6M12 7H21M3 17H12M18 17H21") + O("a", 9, 7, 2.7) + O("a", 15, 17, 2.7)],      // Cài đặt hệ thống & Mẫu thể thức…
  btnHealthReminderMenu: ["ht", O("t", 12, 12, 9.5) + O("m", 12, 12, 9.5) + P("a", "M12 6.5V12L15.5 14")],      // Nhắc nhở nghỉ ngơi…
  btnWordShortcutsMenu: ["ht", R("t", 1.5, 5.5, 21, 13, 2) + R("m", 1.5, 5.5, 21, 13, 2) + P("a", "M5.5 10H5.6M9.8 10H9.9M14.1 10H14.2M18.4 10H18.5M7.5 14.5H16.5")],      // Hướng dẫn phím tắt Word…
  btnOfficeResiliency: ["ht", P("m", "M4.5 8A9 9 0 1 1 3 13") + P("a", "M4 3V8.5H9.5")],      // Khôi phục Add-in trên Word
  btnDisableAddin: ["ht", P("m", "M6.5 6A9 9 0 1 0 17.5 6") + P("a", "M12 2.5V11.5")],      // Tạm tắt Add-in
  btnUserGuidePdfDirect: ["ht", P("t", "M12 6C9.5 4.3 6.5 4 2.5 4V18.5C6.5 18.5 9.5 19 12 20.5C14.5 19 17.5 18.5 21.5 18.5V4C17.5 4 14.5 4.3 12 6Z") + P("m", "M12 6C9.5 4.3 6.5 4 2.5 4V18.5C6.5 18.5 9.5 19 12 20.5C14.5 19 17.5 18.5 21.5 18.5V4C17.5 4 14.5 4.3 12 6Z") + P("a", "M12 6V20.5")],      // Hướng dẫn sử dụng…
  btnAboutAppDirect: ["ht", O("t", 12, 12, 9.5) + O("m", 12, 12, 9.5) + O("af", 12, 7.6, 1.3) + P("a", "M12 11.5V17")],      // Thông tin phần mềm & Tác giả…
};
