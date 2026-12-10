/****************************************************************
 *  SỔ BÁN HÀNG – CHUN & TÚI BÓNG
 *  Phần chạy trên Google Sheet (Apps Script).
 *  - Lưu đơn hàng, thu nợ, bảng giá từng nhà, nợ đầu kỳ
 *  - Gọi AI (Gemini) để nghe ghi âm và điền phiếu
 *  - Cất file ghi âm + ảnh vào Google Drive theo từng ngày
 *
 *  Cài đặt: xem file hướng dẫn. Lần đầu chạy hàm setup().
 ****************************************************************/

const TZ = 'Asia/Ho_Chi_Minh';

const SHEET = {
  SP: 'SanPham', KH: 'KhachHang', GR: 'GiaRieng', BGC: 'BangGiaChung', LS: 'LichSuGia', LSS: 'LichSuSua', ND: 'NguoiDung', GUI: 'DaGuiKhach', DH: 'DonHang',
  CT: 'ChiTiet', TN: 'ThuNo', CN: 'CongNo', NG: 'TheoNgay', CD: 'CaiDat'
};

const HEADERS = {
  SanPham:   ['Tên mặt hàng', 'Nhóm', 'Cỡ', 'Đơn vị', 'Kg chuẩn / đơn vị', 'Cách gọi khác (cho AI hiểu)', 'Đang bán'],
  KhachHang: ['Tên khách', 'SĐT', 'Địa chỉ', 'Nợ đầu kỳ', 'Ghi chú', 'Loại giá'],
  BangGiaChung: ['Mặt hàng', 'Giá sỉ', 'Giá lẻ'],
  GiaRieng:  ['Khách  \\  Giá riêng/kg'],
  LichSuGia: ['Thời gian', 'Người', 'Kiểu', 'Mặt hàng', 'Áp cho', 'Giá cũ', 'Giá mới'],
  DaGuiKhach: ['Thời gian', 'Người gửi', 'Loại phiếu', 'Kỳ / ngày', 'Khách'],
  NguoiDung: ['Tên', 'Mã PIN riêng', 'Được sửa phiếu cũ', 'Ghi chú'],
  LichSuSua: ['Thời gian', 'Người', 'Hành động', 'Mã phiếu', 'Khách', 'Nội dung', 'Dữ liệu cũ (để hoàn tác)', 'Đã hoàn tác'],
  DonHang:   ['Mã đơn', 'Ngày', 'Khách', 'Người ghi', 'Chi tiết', 'Tổng kg', 'Tổng tiền', 'Trả ngay', 'Ghi nợ', 'Trạng thái', 'Ghi âm', 'Ảnh', 'Lời nói (AI nghe)', 'Ghi chú', 'Tạo lúc', 'File IDs'],
  ChiTiet:   ['Mã đơn', 'Ngày', 'Khách', 'Mặt hàng', 'Số lượng', 'Đơn vị', 'Kg', 'Giá/kg', 'Thành tiền', 'Kg từng bao', 'Trạng thái'],
  ThuNo:     ['Mã phiếu', 'Ngày', 'Khách', 'Số tiền', 'Người ghi', 'Trạng thái', 'Ghi âm', 'Ảnh', 'Lời nói (AI nghe)', 'Ghi chú', 'Tạo lúc', 'File IDs'],
  CaiDat:    ['Mục', 'Giá trị', 'Giải thích']
};

// Vị trí cột (tính từ 0)
const DH = { ID: 0, NGAY: 1, KHACH: 2, NGUOI: 3, CHITIET: 4, KG: 5, TIEN: 6, TRA: 7, NO: 8, TT: 9, AUDIO: 10, ANH: 11, LOI: 12, GHICHU: 13, TAO: 14, FILES: 15 };
const CT = { ID: 0, NGAY: 1, KHACH: 2, MH: 3, SL: 4, DV: 5, KG: 6, GIA: 7, TIEN: 8, KGBAO: 9, TT: 10 };
const TN = { ID: 0, NGAY: 1, KHACH: 2, TIEN: 3, NGUOI: 4, TT: 5, AUDIO: 6, ANH: 7, LOI: 8, GHICHU: 9, TAO: 10, FILES: 11 };
const KH = { TEN: 0, SDT: 1, DC: 2, NO: 3, GC: 4, LOAI: 5 };
const SP = { TEN: 0, NHOM: 1, CO: 2, DV: 3, KG: 4, ALIAS: 5, BAN: 6 };

const OK = 'OK';
const GROUP_MARK = '■ ';   // dòng tiêu đề nhóm trong BangGiaChung
const ADD_MARK = '➕';      // dòng hướng dẫn thêm mặt hàng ở cuối BangGiaChung
const LIST_RENAME = { 'Giá sỉ 1': 'Giá sỉ', 'Giá lẻ 1': 'Giá lẻ' };
const LIST_DROP = ['Giá sỉ 2', 'Giá lẻ 2'];      // đã bỏ (12/2026): chỉ còn Giá sỉ + Giá lẻ
const DEFAULT_LIST = 'Giá lẻ';                    // khách mới mặc định giá lẻ
const HUY = 'Hủy';

/* ============================ CÀI ĐẶT ============================ */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Sổ bán hàng')
    .addItem('1. Cài đặt lần đầu', 'setup')
    .addItem('2. Nhập khóa API Gemini', 'nhapKhoaAPI')
    .addItem('3. Kiểm tra kết nối AI', 'kiemTraAI')
    .addSeparator()
    .addItem('Thêm mặt hàng mới…', 'themMatHang')
    .addItem('Xóa mặt hàng ở dòng đang chọn', 'xoaMatHang')
    .addItem('Cập nhật bảng giá theo danh sách mặt hàng', 'dongBoBangGia')
    .addItem('Sửa link ghi âm/ảnh và công thức công nợ', 'suaLoiSheet')
    .addItem('Xuất hóa đơn tổng hợp hôm nay lên Drive', 'xuatTongHopNgay')
    .addItem('Cập nhật file đơn hàng theo tháng', 'capNhatFileDonHangThang')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  migrateOld_(ss);
  Object.keys(HEADERS).forEach(function (name) { ensureSheet_(ss, name, HEADERS[name]); });

  // Mặt hàng mẫu
  const sp = ss.getSheetByName(SHEET.SP);
  if (sp.getLastRow() < 2) {
    const rows = [];
    const tui = [['Túi kính', 10, 'túi bóng kính'], ['Túi 3 lớp', 10, 'túi ba lớp'], ['Túi mờ', 10, ''],
                 ['Túi PE', 30, 'túi pê'], ['Túi zip', 30, 'túi zíp, túi dip'], ['Túi đóng đơn', 25, 'túi đóng hàng']];
    tui.forEach(function (t) {
      rows.push([t[0], 'Túi', '', 'bịch', t[1], (t[2] ? t[2] + ', ' : '') + t[0].toLowerCase() + ' mọi cỡ (vd ' + t[0].toLowerCase() + ' 30 42)', 'Có']);
    });
    PropertiesService.getScriptProperties().setProperty('bagsCollapsed', '1');
    const chun = [['1P', '1 phân'], ['1,5P', '1 phân rưỡi, 1 rưỡi, 1.5P'], ['2P', '2 phân'], ['2,5P', '2 phân rưỡi, 2 rưỡi, 2.5P'],
                  ['3P', '3 phân'], ['3,5P', '3 phân rưỡi, 3 rưỡi, 3.5P'], ['4P', '4 phân'], ['4,5P', '4 phân rưỡi, 4 rưỡi, 4.5P']];
    chun.forEach(function (c) { rows.push(['Chun ' + c[0], 'Chun', c[0], 'bao', '', 'chun ' + c[1], 'Có']); });
    sp.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
    sp.setColumnWidth(1, 170); sp.setColumnWidth(6, 260);
  }

  // Cài đặt
  const cd = ss.getSheetByName(SHEET.CD);
  if (cd.getLastRow() < 2) {
    const pin = String(Math.floor(100000 + Math.random() * 900000));
    cd.getRange(2, 1, 4, 3).setValues([
      ['Mã PIN', pin, 'Mã cả nhà nhập khi mở app lần đầu. Đổi được, nên dài 6 số trở lên.'],
      ['Người dùng', 'Bố, Mẹ, Anh', 'Tên những người ghi sổ, cách nhau bằng dấu phẩy.'],
      ['Tên xưởng', 'Xưởng chun & túi bóng', 'Hiện ở đầu app và trong bảng kê gửi khách.'],
      ['Mô hình AI', 'gemini-2.5-flash', 'Tên mô hình Gemini. Để nguyên nếu không rõ.']
    ]);
  }
  if (getSettings_()['Mô hình AI dự phòng'] === undefined) {
    setSetting_('Mô hình AI dự phòng', 'gemini-flash-lite-latest', 'Dùng khi mô hình chính quá tải. Để nguyên nếu không rõ.');
  }
  cd.getRange(2, 2, 1, 1).setNumberFormat('@');
  cd.setColumnWidth(1, 140); cd.setColumnWidth(2, 220); cd.setColumnWidth(3, 420);

  // Thư mục Drive
  const folder = rootFolder_();
  setSetting_('Thư mục ghi âm & ảnh', folder.getUrl(), 'Ghi âm và ảnh của từng đơn được cất ở đây, chia theo tháng/ngày.');

  CacheService.getScriptCache().remove('schema');
  ensureSchema_();
  formatSheets_(ss);
  buildFormulaSheets_(ss);

  // Xóa trang trống mặc định
  ss.getSheets().forEach(function (sh) {
    const n = sh.getName();
    if (Object.keys(HEADERS).indexOf(n) < 0 && n !== SHEET.CN && n !== SHEET.NG &&
        sh.getLastRow() === 0 && ss.getSheets().length > 1) {
      ss.deleteSheet(sh);
    }
  });

  try {
    SpreadsheetApp.getUi().alert('Đã cài đặt xong.\n\nMã PIN của app: ' + getSettings_()['Mã PIN'] +
      '\n\nBước tiếp theo: menu Sổ bán hàng → Nhập khóa API Gemini.');
  } catch (e) { /* chạy từ trình soạn code thì không có giao diện */ }
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#e8f0fe');
    sh.setFrozenRows(1);
  }
  return sh;
}

function formatSheets_(ss) {
  const money = '#,##0';
  const kg = '#,##0.##';
  const d = 'dd/MM/yyyy';
  const dh = ss.getSheetByName(SHEET.DH);
  dh.getRange('B2:B').setNumberFormat(d);
  dh.getRange('F2:F').setNumberFormat(kg);
  dh.getRange('G2:I').setNumberFormat(money);
  dh.getRange('O2:O').setNumberFormat('dd/MM/yyyy HH:mm');
  dh.setColumnWidth(5, 320); dh.setColumnWidth(13, 280);
  const ct = ss.getSheetByName(SHEET.CT);
  ct.getRange('B2:B').setNumberFormat(d);
  ct.getRange('G2:G').setNumberFormat(kg);
  ct.getRange('H2:I').setNumberFormat(money);
  const tn = ss.getSheetByName(SHEET.TN);
  tn.getRange('B2:B').setNumberFormat(d);
  tn.getRange('D2:D').setNumberFormat(money);
  tn.getRange('K2:K').setNumberFormat('dd/MM/yyyy HH:mm');
  const kh = ss.getSheetByName(SHEET.KH);
  kh.getRange('D2:D').setNumberFormat(money);
  kh.setColumnWidth(1, 180); kh.setColumnWidth(3, 220);
  ss.getSheetByName(SHEET.GR).getRange('B2:ZZ').setNumberFormat(money);
  ss.getSheetByName(SHEET.BGC).getRange('B2:Z').setNumberFormat(money);
  ss.getSheetByName(SHEET.BGC).setColumnWidth(1, 180);
  ss.getSheetByName(SHEET.LS).getRange('A2:A').setNumberFormat('dd/MM/yyyy HH:mm');
  ss.getSheetByName(SHEET.LS).getRange('F2:G').setNumberFormat(money);
}

function buildFormulaSheets_(ss) {
  // CÔNG NỢ – tự tính, không cần sửa tay
  let cn = ss.getSheetByName(SHEET.CN);
  if (!cn) cn = ss.insertSheet(SHEET.CN);
  cn.clear();
  cn.getRange(1, 1, 1, 7).setValues([['Khách', 'Nợ đầu kỳ', 'Tổng mua', 'Trả ngay khi mua', 'Thu nợ', 'CÒN NỢ', 'Mua gần nhất']])
    .setFontWeight('bold').setBackground('#fde7e9');
  cn.setFrozenRows(1);
  cn.getRange('A2').setFormula(fx_(ss, '=IFERROR(SORT(UNIQUE(FILTER(KhachHang!A2:A, KhachHang!A2:A<>""))),)'));
  cn.getRange('B2').setFormula(fx_(ss, '=MAP(A2:A, LAMBDA(k, IF(k="",, SUMIFS(KhachHang!D2:D, KhachHang!A2:A, k))))'));
  cn.getRange('C2').setFormula(fx_(ss, '=MAP(A2:A, LAMBDA(k, IF(k="",, SUMIFS(DonHang!G2:G, DonHang!C2:C, k, DonHang!J2:J, "OK"))))'));
  cn.getRange('D2').setFormula(fx_(ss, '=MAP(A2:A, LAMBDA(k, IF(k="",, SUMIFS(DonHang!H2:H, DonHang!C2:C, k, DonHang!J2:J, "OK"))))'));
  cn.getRange('E2').setFormula(fx_(ss, '=MAP(A2:A, LAMBDA(k, IF(k="",, SUMIFS(ThuNo!D2:D, ThuNo!C2:C, k, ThuNo!F2:F, "OK"))))'));
  cn.getRange('F2').setFormula(fx_(ss, '=ARRAYFORMULA(IF(A2:A="",, B2:B + C2:C - D2:D - E2:E))'));
  cn.getRange('G2').setFormula(fx_(ss, '=MAP(A2:A, LAMBDA(k, IF(k="",, LET(d, MAXIFS(DonHang!B2:B, DonHang!C2:C, k, DonHang!J2:J, "OK"), IF(d=0,, d)))))'));
  cn.getRange('B2:F').setNumberFormat('#,##0');
  cn.getRange('F2:F').setFontWeight('bold').setFontColor('#c5221f');
  cn.getRange('G2:G').setNumberFormat('dd/MM/yyyy');
  cn.setColumnWidth(1, 180);

  // THEO NGÀY – tổng hợp doanh số mỗi ngày
  let ng = ss.getSheetByName(SHEET.NG);
  if (!ng) ng = ss.insertSheet(SHEET.NG);
  ng.clear();
  ng.getRange('A1').setFormula(fx_(ss,
    '=QUERY(DonHang!A:J, "select B, count(A), sum(F), sum(G), sum(H), sum(I) where J = \'OK\' group by B order by B desc ' +
    'label B \'Ngày\', count(A) \'Số đơn\', sum(F) \'Tổng kg\', sum(G) \'Doanh số\', sum(H) \'Thu ngay\', sum(I) \'Nợ mới\'", 1)'));
  ng.getRange('A2:A').setNumberFormat('dd/MM/yyyy');
  ng.getRange('D2:F').setNumberFormat('#,##0');
}

/** Sheet tiếng Việt dùng dấu ";" giữa các tham số. Tự nhận ra và đổi dấu "," ngoài ngoặc kép. */
let SEP_CACHE_ = null;
function fx_(ss, f) {
  if (SEP_CACHE_ === null) {
    const sh = ss.insertSheet('_thu_cong_thuc');
    try {
      sh.getRange('A1').setFormula('=SUM(1,2)');
      SpreadsheetApp.flush();
      SEP_CACHE_ = sh.getRange('A1').getValue() === 3 ? ',' : ';';
    } catch (e) { SEP_CACHE_ = ';'; }
    finally { ss.deleteSheet(sh); }
  }
  if (SEP_CACHE_ === ',') return f;
  let out = '', inQ = false;
  for (let i = 0; i < f.length; i++) {
    const c = f[i];
    if (c === '"') inQ = !inQ;
    out += (c === ',' && !inQ) ? ';' : c;
  }
  return out;
}

/** Gắn link vào ô (không dùng công thức, nên không phụ thuộc ngôn ngữ Sheet). */
function setLink_(sh, row, col, url, label) {
  const cell = sh.getRange(row, col);
  if (!url) { cell.setValue(''); return; }
  cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(label).setLinkUrl(url).build());
}

/** Sửa lại link Nghe/Ảnh của các dòng cũ và dựng lại công thức CongNo, TheoNgay. Chạy 1 lần. */
function suaLoiSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  buildFormulaSheets_(ss);
  [[SHEET.DH, DH.AUDIO, DH.ANH, DH.FILES], [SHEET.TN, TN.AUDIO, TN.ANH, TN.FILES]].forEach(function (t) {
    const sh = sheet_(t[0]);
    rows_(t[0]).forEach(function (r, i) {
      const f = parseFiles_(r[t[3]]);
      relink_(sh, i + 2, t[1] + 1, t[2] + 1, f);
    });
  });
  try { SpreadsheetApp.getUi().alert('Đã sửa xong link ghi âm/ảnh và công thức công nợ.'); } catch (e) { }
}

function relink_(sh, row, audioCol, photoCol, files) {
  let aUrl = '', pUrl = '';
  try { if (files.audio) aUrl = DriveApp.getFileById(files.audio).getUrl(); } catch (e) { }
  try { if (files.photos.length) pUrl = DriveApp.getFileById(files.photos[0]).getUrl(); } catch (e) { }
  setLink_(sh, row, audioCol, aUrl, 'Nghe');
  setLink_(sh, row, photoCol, pUrl, 'Ảnh (' + files.photos.length + ')');
}

/** Đổi trang BangGia cũ thành GiaRieng (giá riêng từng nhà). */
function migrateOld_(ss) {
  const old = ss.getSheetByName('BangGia');
  if (old && !ss.getSheetByName(SHEET.GR)) {
    old.setName(SHEET.GR);
    old.getRange(1, 1).setValue(HEADERS.GiaRieng[0]);
  }
}

/** Đảm bảo Sheet có đủ trang/cột cho bản mới. Chạy tự động, nhớ 6 tiếng. */
function ensureSchema_() {
  const cache = CacheService.getScriptCache();
  if (cache.get('schema') === 'v11') return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  migrateOld_(ss);
  ensureSheet_(ss, SHEET.GR, HEADERS.GiaRieng);
  const isNewBgc = !ss.getSheetByName(SHEET.BGC);
  ensureSheet_(ss, SHEET.BGC, HEADERS.BangGiaChung);
  ensureSheet_(ss, SHEET.LS, HEADERS.LichSuGia);
  const kh = ss.getSheetByName(SHEET.KH);
  if (String(kh.getRange(1, KH.LOAI + 1).getValue()).trim() === '') {
    kh.getRange(1, KH.LOAI + 1).setValue('Loại giá').setFontWeight('bold').setBackground('#e8f0fe');
  }
  migrateTwoLists_();
  // Đổi tên loại giá cũ của khách: Giá sỉ 1 → Giá sỉ, Giá lẻ 1 → Giá lẻ
  const kd = rows_(SHEET.KH);
  kd.forEach(function (r, i) {
    const t = String(r[KH.LOAI] || '').trim();
    if (LIST_RENAME[t]) kh.getRange(i + 2, KH.LOAI + 1).setValue(LIST_RENAME[t]);
  });
  collapseBags_();
  // Mô hình AI: gemini-flash-latest hay bị quá tải → dùng gemini-2.5-flash, dự phòng flash-lite
  const st = getSettings_();
  if (String(st['Mô hình AI'] || '').trim() === 'gemini-flash-latest') setSetting_('Mô hình AI', 'gemini-2.5-flash');
  if (st['Mô hình AI dự phòng'] === undefined) setSetting_('Mô hình AI dự phòng', 'gemini-flash-lite-latest', 'Dùng khi mô hình chính quá tải. Để nguyên nếu không rõ.');
  ensureSheet_(ss, SHEET.LSS, HEADERS.LichSuSua);
  migrateUsers_(ss);
  ensureSheet_(ss, SHEET.GUI, HEADERS.DaGuiKhach);
  MEMO_ = {};
  dongBoBangGia();
  if (isNewBgc) {
    const b = ss.getSheetByName(SHEET.BGC);
    b.getRange('B2:Z').setNumberFormat('#,##0');
    b.setColumnWidth(1, 180);
    const l = ss.getSheetByName(SHEET.LS);
    l.getRange('A2:A').setNumberFormat('dd/MM/yyyy HH:mm');
    l.getRange('F2:G').setNumberFormat('#,##0');
  }
  cache.put('schema', 'v11', 21600);
}

/** Đồng bộ bảng giá:
 *  - Mặt hàng gõ thêm thẳng vào BangGiaChung → tự thêm vào SanPham (đoán nhóm theo tiêu đề nhóm phía trên hoặc theo tên).
 *  - Dựng lại BangGiaChung theo nhóm, có dòng tiêu đề ngăn cách, giữ nguyên giá đã nhập.
 *  - GiaRieng đủ cột; ô "Loại giá" của khách có danh sách chọn. */
function dongBoBangGia() {
  bumpVer_(); MEMO_ON_ = false;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bgc = ss.getSheetByName(SHEET.BGC);
  if (bgc) {
    importTypedProducts_(bgc);
    rebuildBGC_(bgc);
  }
  const gr = ss.getSheetByName(SHEET.GR);
  if (gr) rebuildGR_(gr);
  try {
    const lists = readListPrices_().lists;
    if (lists.length) {
      const rule = SpreadsheetApp.newDataValidation().requireValueInList(lists, true).setAllowInvalid(true).build();
      ss.getSheetByName(SHEET.KH).getRange(2, KH.LOAI + 1, 999, 1).setDataValidation(rule);
    }
  } catch (e) { }
}

/** Nhóm tính giá chung cho mọi cỡ: các nhóm bán theo bịch (túi). Chun (bán theo bao) tính giá từng cỡ. */
function groupKey_(g) { return GROUP_MARK + g; }
function groupPricedMap_() { return {}; }   // (bản cũ) nay mỗi loại túi là 1 mặt hàng, không còn giá theo nhóm

/** Một lần: bỏ kích cỡ túi. Mỗi nhóm túi (Túi kính 30x42, 32x40…) gộp thành 1 mặt hàng "Túi kính" thuộc nhóm "Túi".
 *  Giá ở dòng ■ nhóm và giá riêng theo nhóm được giữ nguyên. Các cỡ cũ chỉ bị ẩn, đơn cũ không đổi. */
function collapseBags_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('bagsCollapsed')) return;
  const sp = sheet_(SHEET.SP);
  const all = rows_(SHEET.SP);
  const groups = {}, order = [];
  all.forEach(function (r, i) {
    const g = String(r[SP.NHOM]).trim(), unit = String(r[SP.DV]).trim().toLowerCase();
    if (!g || unit === 'bao' || g === 'Túi') return;
    const active = String(r[SP.BAN]).trim().toLowerCase() !== 'không';
    if (!groups[g]) { groups[g] = { kg: r[SP.KG], sizes: [], rows: [], alias: '' }; order.push(g); }
    groups[g].rows.push(i);
    if (active) groups[g].sizes.push(String(r[SP.CO]).trim());
  });
  const keep = order.filter(function (g) { return groups[g].sizes.length; });
  keep.forEach(function (g) { groups[g].rows.forEach(function (i) { sp.getRange(i + 2, SP.BAN + 1).setValue('Không'); }); });
  if (keep.length) {
    const known = all.map(function (r) { return String(r[SP.TEN]).trim(); });
    const rows = keep.filter(function (g) { return known.indexOf(g) < 0; }).map(function (g) {
      const lg = g.toLowerCase();
      return [g, 'Túi', '', 'bịch', groups[g].kg, lg + ' mọi cỡ (vd ' + groups[g].sizes.slice(0, 3).map(function (z) { return lg + ' ' + z.replace(/x/i, ' '); }).join(', ') + ')', 'Có'];
    });
    if (rows.length) { sp.insertRowsBefore(2, rows.length); sp.getRange(2, 1, rows.length, 7).setValues(rows); }
    // BangGiaChung: dòng "■ Túi kính" → "Túi kính" (giữ giá)
    const bgc = sheet_(SHEET.BGC);
    if (bgc && bgc.getLastRow() > 1) {
      const col = bgc.getRange(2, 1, bgc.getLastRow() - 1, 1).getValues();
      col.forEach(function (r, i) {
        const n = String(r[0]).trim();
        if (n.indexOf(GROUP_MARK.trim()) === 0 && keep.indexOf(n.replace(GROUP_MARK.trim(), '').trim()) >= 0) bgc.getRange(i + 2, 1).setValue(n.replace(GROUP_MARK.trim(), '').trim());
      });
    }
    // GiaRieng: cột "■ Túi kính" → "Túi kính"
    const gr = sheet_(SHEET.GR);
    if (gr && gr.getLastColumn() > 1) {
      const head = gr.getRange(1, 1, 1, gr.getLastColumn()).getValues()[0];
      head.forEach(function (h, j) {
        const n = String(h).trim();
        if (n.indexOf(GROUP_MARK.trim()) === 0 && keep.indexOf(n.replace(GROUP_MARK.trim(), '').trim()) >= 0) gr.getRange(1, j + 1).setValue(n.replace(GROUP_MARK.trim(), '').trim());
      });
    }
  }
  props.setProperty('bagsCollapsed', '1');
}

/** Giá riêng cũ đặt theo từng cỡ túi → chuyển lên giá riêng của cả nhóm. */
function migrateOverridesToGroups_() {
  const gr = sheet_(SHEET.GR);
  if (!gr || gr.getLastRow() < 2 || gr.getLastColumn() < 2) return;
  const gp = groupPricedMap_();
  const prodGroup = {};
  readProducts_().forEach(function (p) { prodGroup[p.name] = p.group; });
  const nr = gr.getLastRow(), nc = gr.getLastColumn();
  const v = gr.getRange(1, 1, nr, nc).getValues();
  const head = v[0].map(function (h) { return String(h).trim(); });
  let changed = false;
  for (let i = 1; i < v.length; i++) {
    for (let j = 1; j < head.length; j++) {
      const g = prodGroup[head[j]];
      if (!g || !gp[g] || !(num_(v[i][j]) > 0)) continue;
      const key = groupKey_(g);
      let gj = head.indexOf(key);
      if (gj < 0) { head.push(key); gj = head.length - 1; v.forEach(function (r, k) { r.push(k === 0 ? key : ''); }); }
      if (!(num_(v[i][gj]) > 0)) v[i][gj] = v[i][j];
      v[i][j] = '';
      changed = true;
    }
  }
  if (changed) gr.getRange(1, 1, v.length, head.length).setValues(v);
}

function allProductRows_() {
  return rows_(SHEET.SP).map(function (r) {
    return { name: String(r[SP.TEN]).trim(), group: String(r[SP.NHOM]).trim(), unit: String(r[SP.DV]).trim(), kg: r[SP.KG],
             active: String(r[SP.BAN]).trim().toLowerCase() !== 'không' };
  }).filter(function (p) { return p.name; });
}

/** Mặt hàng gõ tay vào BangGiaChung mà SanPham chưa có → thêm vào SanPham. */
function importTypedProducts_(bgc) {
  if (bgc.getLastRow() < 2) return;
  const all = allProductRows_();
  const known = all.map(function (p) { return p.name; });
  const groups = [];
  all.forEach(function (p) { if (p.group && groups.indexOf(p.group) < 0) groups.push(p.group); });
  const col = bgc.getRange(2, 1, bgc.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]).trim(); });
  let headerGroup = '';
  col.forEach(function (name) {
    if (!name) return;
    if (name.indexOf(GROUP_MARK.trim()) === 0) { headerGroup = name.replace(GROUP_MARK.trim(), '').trim(); return; }
    if (name.indexOf(ADD_MARK) === 0) { headerGroup = ''; return; }
    if (known.some(function (k) { return k.toLowerCase() === name.toLowerCase(); })) return;
    addTypedName_(name, groups, headerGroup);
    known.push(name);
  });
}

/** Tên gõ tay → nhóm + cỡ. Khớp nhóm có sẵn theo đầu tên; không khớp thì theo tiêu đề nhóm phía trên;
 *  vẫn không có thì tạo nhóm mới = tên bỏ chữ cuối (vd "Túi hột xoài 20x30" → nhóm "Túi hột xoài", cỡ "20x30"). */
function addTypedName_(name, groups, headerGroup) {
  name = name.replace(/\s+/g, ' ').trim();
  let g = '';
  groups.forEach(function (x) { if (name.toLowerCase().indexOf(x.toLowerCase() + ' ') === 0 && x.length > g.length) g = x; });
  if (g) name = g + name.slice(g.length);                       // giữ đúng chữ hoa/thường của nhóm
  let size;
  if (g) size = name.slice(g.length).trim();
  else if (headerGroup) { g = headerGroup; size = name; name = g + ' ' + size; }   // gõ "30x45" dưới tiêu đề ■ Túi kính
  else {
    const parts = name.split(' ');
    if (parts.length < 2) { g = name; size = ''; }
    else { size = parts.pop(); g = parts.join(' '); }
  }
  if (groups.indexOf(g) < 0) groups.push(g);
  return addProductRow_(g, size, name);
}

/** Thêm 1 dòng vào SanPham, ngay dưới mặt hàng cuối cùng cùng nhóm. */
function addProductRow_(group, size, nameOpt, unitOpt, kgOpt) {
  const sh = sheet_(SHEET.SP);
  const all = rows_(SHEET.SP);
  let lastIdx = -1, tpl = null;
  all.forEach(function (r, i) { if (String(r[SP.NHOM]).trim() === group) { lastIdx = i; tpl = r; } });
  const unit = unitOpt || (tpl ? String(tpl[SP.DV]).trim() : (group.toLowerCase().indexOf('chun') === 0 ? 'bao' : 'bịch'));
  const kg = kgOpt !== undefined && kgOpt !== null && kgOpt !== '' ? Number(kgOpt) : (tpl ? tpl[SP.KG] : '');
  const name = nameOpt || (group + ' ' + size);
  const isChun = group.toLowerCase().indexOf('chun') === 0;
  const spoken = isChun
    ? 'chun ' + size.replace(/P$/i, '').replace(',5', ' rưỡi').replace('.5', ' rưỡi') + ' phân'
    : (/\d+x\d+/i.test(size) ? size.replace(/x/i, ' ') + ', ' + size.replace(/x/i, ' nhân ') : '');
  const row = [name, group, size, unit, kg, spoken, 'Có'];
  if (lastIdx >= 0 && lastIdx < all.length - 1) {
    sh.insertRowAfter(lastIdx + 2);
    sh.getRange(lastIdx + 3, 1, 1, row.length).setValues([row]);
  } else {
    sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
  }
  return name;
}

/** Dựng lại BangGiaChung: tiêu đề nhóm ■ + các mặt hàng đang bán, giữ giá. */
function rebuildBGC_(bgc) {
  const nr = Math.max(1, bgc.getLastRow()), nc = Math.max(2, bgc.getLastColumn());
  const v = bgc.getRange(1, 1, nr, nc).getValues();
  const oldHead = v[0].map(function (h) { const t = String(h).trim(); return LIST_RENAME[t] || t; });
  // Cột giá: 4 cột chuẩn trước, rồi các cột anh tự thêm
  const head = HEADERS.BangGiaChung.slice();
  oldHead.slice(1).forEach(function (h) { if (h && head.indexOf(h) < 0 && LIST_DROP.indexOf(h) < 0) head.push(h); });
  const old = {};
  for (let i = 1; i < v.length; i++) {
    let n = String(v[i][0]).trim();
    if (!n || n.indexOf(ADD_MARK) === 0) continue;
    if (n.indexOf(GROUP_MARK.trim()) === 0) n = groupKey_(n.replace(GROUP_MARK.trim(), '').trim());
    old[n] = {};
    for (let j = 1; j < oldHead.length; j++) if (oldHead[j]) old[n][oldHead[j]] = v[i][j];
  }
  const prods = readProducts_();
  const order = [], byGroup = {};
  prods.forEach(function (p) { if (!byGroup[p.group]) { byGroup[p.group] = []; order.push(p.group); } byGroup[p.group].push(p.name); });
  const out = [head];
  const groupRows = [];
  const gp = groupPricedMap_();
  const cell = function (n, h) { const x = old[n] ? old[n][h] : ''; return x === undefined || x === null ? '' : x; };
  order.forEach(function (g) {
    groupRows.push(out.length + 1);
    const gk = groupKey_(g);
    const hr = [gk];
    for (let j = 1; j < head.length; j++) {
      let x = gp[g] ? cell(gk, head[j]) : '';
      // nhóm túi chưa có giá nhóm → lấy giá cỡ đầu tiên đã nhập trước đây
      if (gp[g] && !(num_(x) > 0)) byGroup[g].some(function (n) { const y = cell(n, head[j]); if (num_(y) > 0) { x = y; return true; } return false; });
      hr.push(x);
    }
    out.push(hr);
    byGroup[g].forEach(function (n) {
      const r = [n];
      for (let j = 1; j < head.length; j++) r.push(gp[g] ? '' : cell(n, head[j]));
      out.push(r);
    });
  });
  bgc.clear();
  bgc.getRange(1, 1, out.length, head.length).setValues(out);
  bgc.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#e8f0fe');
  groupRows.forEach(function (r) { bgc.getRange(r, 1, 1, head.length).setFontWeight('bold').setBackground('#d9ead3'); });
  bgc.getRange(2, 2, Math.max(1, out.length - 1), head.length - 1).setNumberFormat('#,##0');
  bgc.setFrozenRows(1); bgc.setFrozenColumns(1);
  bgc.setColumnWidth(1, 180);
}

/** Dựng lại GiaRieng: mỗi nhà 1 dòng (đủ mọi khách), cột Loại giá, rồi các mặt hàng đang bán (túi trước, chun sau).
 *  Giữ giá riêng đã có; giá ở cột cỡ túi cũ (vd "Túi kính 30x42") chuyển sang "Túi kính" nếu ô đó còn trống. */
function rebuildGR_(gr) {
  const prods = readProducts_();
  const names = prods.map(function (p) { return p.name; });
  const custs = readCustomers_();
  const nr = Math.max(1, gr.getLastRow()), nc = Math.max(1, gr.getLastColumn());
  const v = gr.getRange(1, 1, nr, nc).getValues();
  const oh = v[0].map(function (h) { return String(h).trim(); });
  const old = {}, order = [];
  for (let i = 1; i < v.length; i++) {
    const c = String(v[i][0]).trim();
    if (!c) continue;
    if (!old[c]) { old[c] = {}; order.push(c); }
    for (let j = 1; j < oh.length; j++) {
      const price = num_(v[i][j]);
      if (!oh[j] || oh[j] === 'Loại giá' || !(price > 0)) continue;
      let key = oh[j];
      if (names.indexOf(key) < 0) {           // cột cũ không còn bán → gộp về mặt hàng chung tên
        const p = prods.filter(function (x) { return key.toLowerCase().indexOf(x.name.toLowerCase() + ' ') === 0; })[0];
        if (!p) continue;
        key = p.name;
      }
      if (!old[c][key]) old[c][key] = price;
    }
  }
  const rowsNames = custs.map(function (c) { return c.name; });
  order.forEach(function (c) { if (rowsNames.indexOf(c) < 0) rowsNames.push(c); });
  const typeOf = {}; custs.forEach(function (c) { typeOf[c.name] = c.type; });
  const head = ['Khách  \\  Giá riêng/kg', 'Loại giá'].concat(names);
  const out = [head].concat(rowsNames.map(function (c) {
    return [c, typeOf[c] || ''].concat(names.map(function (n) { return old[c] && old[c][n] ? old[c][n] : ''; }));
  }));
  gr.clear();
  gr.getRange(1, 1, out.length, head.length).setValues(out);
  gr.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#e8f0fe');
  let col = 3;
  const groupsSeen = [];
  prods.forEach(function (p) {
    if (groupsSeen.indexOf(p.group) < 0) groupsSeen.push(p.group);
    const color = ['#cfe2f3', '#d9ead3', '#fce5cd', '#ead1dc'][groupsSeen.indexOf(p.group) % 4];
    gr.getRange(1, col).setBackground(color);
    col++;
  });
  if (out.length > 1) {
    gr.getRange(2, 2, out.length - 1, 1).setBackground('#f3f3f3').setFontColor('#666666');
    if (names.length) gr.getRange(2, 3, out.length - 1, names.length).setNumberFormat('#,##0');
  }
  gr.setFrozenRows(1); gr.setFrozenColumns(2);
  gr.setColumnWidth(1, 160); gr.setColumnWidth(2, 80);
  try {
    const lists = readListPrices_().lists;
    if (lists.length && out.length > 1) gr.getRange(2, 2, out.length - 1, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(lists, true).setAllowInvalid(true).build());
  } catch (e) { }
}

/** Thêm mặt hàng mới từ app (nút ＋). */
function addProduct_(p) {
  const group = String(p.group || '').trim();
  const full = String(p.fullName || '').trim();
  const size = full ? '' : String(p.size || '').trim();
  if (!group || !(size || full)) throw new Error('Thiếu nhóm hoặc tên mặt hàng.');
  const name = full || (group + ' ' + size);
  const sh = sheet_(SHEET.SP);
  const all = rows_(SHEET.SP);
  for (let i = 0; i < all.length; i++) {
    if (String(all[i][SP.TEN]).trim().toLowerCase() === name.toLowerCase()) {
      if (String(all[i][SP.BAN]).trim().toLowerCase() === 'không') { sh.getRange(i + 2, SP.BAN + 1).setValue('Có'); break; }
      throw new Error('Đã có mặt hàng ' + name + '.');
    }
    if (i === all.length - 1) addProductRow_(group, size, name, p.unit, p.kgStd);
  }
  if (!all.length) addProductRow_(group, size, name, p.unit, p.kgStd);
  dongBoBangGia();
  const changes = Object.keys(p.prices || {}).filter(function (l) { return num_(p.prices[l]) > 0; })
    .map(function (l) { return { product: name, list: l, price: p.prices[l] }; });
  setListPrices_(changes, p.user);
  logPrice_([[new Date(), String(p.user || ''), 'Thêm mặt hàng', name, '', '', '']]);
  return { ok: true, name: name };
}

/** Xóa mặt hàng (nút －): chỉ ẩn đi, đơn cũ giữ nguyên. */
function removeProduct_(p) {
  const name = String(p.name || '').trim();
  const sh = sheet_(SHEET.SP);
  const all = rows_(SHEET.SP);
  for (let i = 0; i < all.length; i++) {
    if (String(all[i][SP.TEN]).trim() === name) {
      sh.getRange(i + 2, SP.BAN + 1).setValue('Không');
      dongBoBangGia();
      logPrice_([[new Date(), String(p.user || ''), 'Xóa mặt hàng', name, '', '', '']]);
      return { ok: true };
    }
  }
  throw new Error('Không tìm thấy mặt hàng ' + name);
}

/** Menu: Thêm mặt hàng mới… */
function themMatHang() {
  const ui = SpreadsheetApp.getUi();
  const groups = [];
  readProducts_().forEach(function (p) { if (groups.indexOf(p.group) < 0) groups.push(p.group); });
  const r = ui.prompt('Thêm mặt hàng mới',
    'Gõ tên đầy đủ: nhóm + cỡ, ví dụ "Túi kính 30x45" hoặc "Chun 5P".\nCác nhóm đang có: ' + groups.join(', '),
    ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const name = r.getResponseText().trim();
  if (!name) return;
  if (readProducts_().some(function (p) { return p.name.toLowerCase() === name.toLowerCase(); })) { ui.alert('Đã có mặt hàng ' + name + '.'); return; }
  // mặt hàng đã ẩn trước đây → hiện lại
  const sp = sheet_(SHEET.SP);
  const all = rows_(SHEET.SP);
  let done = false;
  all.forEach(function (row, i) {
    if (!done && String(row[SP.TEN]).trim().toLowerCase() === name.toLowerCase()) { sp.getRange(i + 2, SP.BAN + 1).setValue('Có'); done = true; }
  });
  const added = done ? name : addTypedName_(name, groups, '');
  dongBoBangGia();
  logPrice_([[new Date(), 'Sheet', 'Thêm mặt hàng', added, '', '', '']]);
  ui.alert('Đã thêm "' + added + '". Điền giá vào trang BangGiaChung.');
}

/** Menu: Xóa mặt hàng ở dòng đang chọn (trang BangGiaChung hoặc SanPham). */
function xoaMatHang() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  if ([SHEET.BGC, SHEET.SP].indexOf(sh.getName()) < 0) { ui.alert('Mở trang BangGiaChung, bấm vào dòng mặt hàng cần xóa rồi chọn lại mục này.'); return; }
  const row = sh.getActiveRange().getRow();
  const name = String(sh.getRange(row, 1).getValue()).trim();
  if (row < 2 || !readProducts_().some(function (p) { return p.name === name; })) { ui.alert('Dòng đang chọn không phải một mặt hàng.'); return; }
  const ok = ui.alert('Xóa "' + name + '"?', 'Mặt hàng sẽ không hiện trong bảng giá và khi ghi đơn nữa. Đơn cũ vẫn giữ nguyên.', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  removeProduct_({ name: name, user: 'Sheet' });
}

/** Gõ tên mặt hàng mới vào cột A của BangGiaChung → tự thêm và xếp vào đúng nhóm. */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    bumpVer_();                                  // sửa tay trên Sheet → app lấy dữ liệu mới
    if (e.range.getSheet().getName() === SHEET.CD) CacheService.getScriptCache().remove('settings');
    if (e.range.getSheet().getName() === SHEET.ND) CacheService.getScriptCache().remove('users');
    const sh = e.range.getSheet();
    // Sửa "Loại giá" ở trang GiaRieng → cập nhật luôn KhachHang
    if (sh.getName() === SHEET.GR && e.range.getColumn() === 2 && e.range.getRow() > 1) {
      const name = String(sh.getRange(e.range.getRow(), 1).getValue()).trim();
      const kd = rows_(SHEET.KH);
      for (let i = 0; i < kd.length; i++) if (String(kd[i][KH.TEN]).trim() === name) { sheet_(SHEET.KH).getRange(i + 2, KH.LOAI + 1).setValue(e.value || ''); break; }
      return;
    }
    if (sh.getName() !== SHEET.BGC || e.range.getColumn() !== 1 || e.range.getRow() < 2) return;
    const v = String(e.value || '').trim();
    if (!v || v.indexOf(GROUP_MARK.trim()) === 0 || v.indexOf(ADD_MARK) === 0) return;
    if (readProducts_().some(function (p) { return p.name.toLowerCase() === v.toLowerCase(); })) return;
    dongBoBangGia();
    CacheService.getScriptCache().remove('init');
  } catch (err) { }
}

function nhapKhoaAPI() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Khóa API Gemini',
    'Dán khóa API lấy từ aistudio.google.com (bắt đầu bằng "AIza..."). Khóa được cất riêng, không hiện trên Sheet.',
    ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const key = r.getResponseText().trim();
  if (!key) return;
  PropertiesService.getScriptProperties().setProperty('GEMINI_KEY', key);
  ui.alert('Đã lưu khóa. Chọn "Kiểm tra kết nối AI" để thử.');
}

function kiemTraAI() {
  let msg;
  try {
    const out = geminiText_('Trả lời đúng một chữ: "OK"');
    msg = 'Kết nối AI thành công. AI trả lời: ' + out;
  } catch (e) {
    msg = 'Lỗi: ' + e.message;
  }
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
}

/* ============================ API CHO APP ============================ */

function doGet() {
  return ContentService.createTextOutput('Sổ bán hàng: API đang chạy.');
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    out = handle_(req);
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(req) {
  ensureSchema_();
  const p = req.payload || {};
  const auth = checkPin_(req.pin, req.user !== undefined ? req.user : p.user);
  // Người ghi luôn là người đã xác thực (không giả tên người khác được)
  if (auth.user) p.user = auth.user;
  switch (req.action) {
    case 'hello':      return hello_(auth);
    case 'setMyPin':   return withLock_(function () { return setMyPin_(auth, p); });
    case 'init':       return Object.assign({ ok: true }, cached_('init', initData_));
    case 'parseVoice': return Object.assign({ ok: true }, parseVoice_(p));
    case 'parseText':  return Object.assign({ ok: true }, parseText_(p));
    case 'discard':    return discard_(p);
    case 'save':       return withLock_(function () { return save_(p); });
    case 'cancel':     return withLock_(function () { return cancel_(p); });
    case 'edit':       return withLock_(function () { return edit_(p); });
    case 'undo':       return withLock_(function () { return undo_(p); });
    case 'history':    return { ok: true, items: history_(p) };
    case 'day':        { const dd = validDate_(p.date) || todayStr_();
                         return Object.assign({ ok: true }, cached_('day:' + dd, function () { return day_(dd); }), { sent: cached_('sent', sent_).hd[dd] || {} }); }
    case 'debts':      return Object.assign({ ok: true }, cached_('debts', debts_), { sent: cached_('sent', sent_).no });
    case 'markSent':   return withLock_(function () { return markSent_(p); });
    case 'uploadDaily': { const url = xuatTongHopNgay(validDate_(p.date) || todayStr_());
                          let months = []; try { months = syncMonths_(false); } catch (e) { }
                          return { ok: true, url: url || '', months: months }; }
    case 'report':     return Object.assign({ ok: true }, cached_('rep:' + p.from + ':' + p.to, function () { return report_(p); }));
    case 'customer':   return Object.assign({ ok: true }, cached_('cust:' + String(p.name || '').slice(0, 80), function () { return customer_(p.name); }));
    case 'setPrices':  return withLock_(function () { setOverrides_(p.customer, p.prices || {}, p.user); return { ok: true }; });
    case 'setListPrices': return withLock_(function () { return { ok: true, changed: setListPrices_(p.changes, p.user) }; });
    case 'adjustPrices':  return withLock_(function () { return adjustPrices_(p); });
    case 'priceLog':   return { ok: true, log: cached_('plog', function () { return priceLog_(p.limit); }) };
    case 'setCustomer': return withLock_(function () { return setCustomer_(p); });
    case 'addProduct': return withLock_(function () { return addProduct_(p); });
    case 'removeProduct': return withLock_(function () { return removeProduct_(p); });
    case 'file':       return Object.assign({ ok: true }, file_(p.id));
    case 'aiPing':     return Object.assign({ ok: true }, aiPing_());
    default: throw new Error('Không rõ yêu cầu: ' + req.action);
  }
}

/**
 * Mã PIN riêng (trang NguoiDung) → biết ngay là ai.
 * Mã PIN chung (CaiDat) → chỉ dùng được cho người CHƯA có mã riêng.
 */
function checkPin_(pin, user) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('pinfail') || 0);
  if (fails >= 10) throw new Error('Nhập sai mã PIN quá nhiều lần. Đợi 10 phút rồi thử lại.');
  pin = String(pin || '').trim(); user = String(user || '').trim();
  const list = users_();
  const owner = pin ? list.filter(function (u) { return u.pin && u.pin === pin; })[0] : null;
  if (owner) return { user: owner.name, own: true };
  const shared = String(getSettings_()['Mã PIN'] || '').trim();
  if (!shared || pin !== shared) {
    cache.put('pinfail', String(fails + 1), 600);
    throw new Error('PIN_SAI');
  }
  const u = list.filter(function (x) { return x.name === user; })[0];
  if (u && u.pin) throw new Error('PIN_RIENG');
  return { user: user, own: false };
}

/** Danh sách người dùng từ trang NguoiDung. */
function users_() {
  return memo_('users', function () {
    const c = CacheService.getScriptCache();
    try { const hit = c.get('users'); if (hit) return JSON.parse(hit); } catch (e) { }
    const out = [];
    if (sheet_(SHEET.ND)) rows_(SHEET.ND).forEach(function (r) {
      const name = String(r[0] || '').trim();
      if (!name) return;
      out.push({ name: name, pin: String(r[1] || '').trim(), editor: /^(có|co|x|yes|1|true)$/i.test(String(r[2]).trim()) });
    });
    try { c.put('users', JSON.stringify(out), 300); } catch (e) { }
    return out;
  });
}
function clearUsers_() { try { CacheService.getScriptCache().remove('users'); } catch (e) { } delete MEMO_['users']; delete MEMO_['rows:' + SHEET.ND]; }
function userNames_() { return users_().map(function (u) { return u.name; }); }
function editorNames_() { return users_().filter(function (u) { return u.editor; }).map(function (u) { return u.name; }); }

/** Một lần: chuyển "Người dùng" + "Người được sửa phiếu cũ" từ CaiDat sang trang NguoiDung. */
function migrateUsers_(ss) {
  const ex = ss.getSheetByName(SHEET.ND);
  if (ex && ex.getLastRow() > 1) return;
  const st = getSettings_();
  const names = splitList_(st['Người dùng']), eds = splitList_(st['Người được sửa phiếu cũ']);
  const sh = ensureSheet_(ss, SHEET.ND, HEADERS.NguoiDung);
  const rows = (names.length ? names : ['Tôi']).map(function (n) {
    return [n, '', eds.indexOf(n) >= 0 ? 'Có' : 'Không', ''];
  });
  sh.getRange(2, 1, rows.length, 4).setValues(rows);
  sh.getRange('B2:B').setNumberFormat('@');
  sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 130); sh.setColumnWidth(3, 150); sh.setColumnWidth(4, 360);
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(['Có', 'Không'], true).build();
  sh.getRange('C2:C50').setDataValidation(rule);
  sh.getRange('E1').setValue('Mỗi người một dòng. "Mã PIN riêng" để trống thì người đó vào bằng Mã PIN chung (trang CaiDat). ' +
    'Ai có mã riêng thì chỉ mã đó vào được tên mình. "Được sửa phiếu cũ" = Có: được sửa/hủy mọi phiếu và hoàn tác.');
  // Xóa 2 dòng cũ trong CaiDat
  const cd = ss.getSheetByName(SHEET.CD);
  const data = cd.getRange(1, 1, cd.getLastRow(), 1).getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    const k = String(data[i][0]).trim();
    if (k === 'Người dùng' || k === 'Người được sửa phiếu cũ') cd.deleteRow(i + 1);
  }
  try { CacheService.getScriptCache().remove('settings'); } catch (e) { }
  delete MEMO_['settings']; delete MEMO_['rows:' + SHEET.CD];
  clearUsers_();
}

function hello_(auth) {
  const shop = getSettings_()['Tên xưởng'] || '';
  if (auth.own) return { ok: true, me: auth.user, users: [auth.user], shop: shop };
  // Mã chung: chỉ chọn được những người chưa có mã riêng
  const free = users_().filter(function (u) { return !u.pin; }).map(function (u) { return u.name; });
  return { ok: true, users: free, shop: shop };
}

/** Tự đặt / đổi mã PIN riêng của mình. */
function setMyPin_(auth, p) {
  const me = String(auth.user || '').trim();
  if (!me) throw new Error('Chưa chọn tên người dùng.');
  const np = String(p.newPin || '').trim();
  if (!/^\d{4,12}$/.test(np)) throw new Error('Mã PIN riêng phải là 4–12 chữ số.');
  if (np === String(getSettings_()['Mã PIN'] || '').trim()) throw new Error('Mã riêng phải khác mã PIN chung.');
  clearUsers_();
  const list = users_();
  if (list.some(function (u) { return u.name !== me && u.pin === np; })) throw new Error('Mã này trùng với người khác, chọn mã khác.');
  const sh = sheet_(SHEET.ND);
  const data = rows_(SHEET.ND);
  let found = false;
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === me) { sh.getRange(i + 2, 2).setNumberFormat('@').setValue(np); found = true; break; }
  }
  if (!found) throw new Error('Không thấy tên ' + me + ' trong trang NguoiDung.');
  clearUsers_();
  return { ok: true };
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  MEMO_ON_ = false; MEMO_ = {};
  try { return fn(); } finally { bumpVer_(); MEMO_ON_ = true; lock.releaseLock(); }
}

/* ============================ ĐỌC DỮ LIỆU ============================ */

let SS_ = null;
function ss_() { return SS_ || (SS_ = SpreadsheetApp.getActiveSpreadsheet()); }
function sheet_(name) { return ss_().getSheetByName(name); }

/* Nhớ tạm trong 1 lần chạy (chỉ khi chỉ đọc). Khi ghi dữ liệu thì tắt nhớ tạm. */
let MEMO_ = {}, MEMO_ON_ = true;
function memo_(key, fn) {
  if (!MEMO_ON_) return fn();
  if (!(key in MEMO_)) MEMO_[key] = fn();
  return MEMO_[key];
}

function rows_(name) {
  return memo_('rows:' + name, function () {
    const sh = sheet_(name);
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  });
}

/* Phiên bản dữ liệu: đổi mỗi khi có ghi (app hoặc sửa tay trên Sheet) → bộ nhớ tạm cũ tự hết hiệu lực. */
function dataVer_() {
  const c = CacheService.getScriptCache();
  let v = c.get('ver');
  if (!v) { v = String(Date.now()); c.put('ver', v, 21600); }
  return v;
}
function bumpVer_() {
  try { CacheService.getScriptCache().put('ver', String(Date.now()), 21600); } catch (e) { }
  try { PropertiesService.getScriptProperties().setProperty('syncDirty', '1'); } catch (e) { }   // file tháng cần cập nhật
  MEMO_ = {};
}
/** Lấy từ bộ nhớ tạm của máy chủ (tối đa 10 phút), không có thì tính rồi cất. */
function cached_(key, fn) {
  const c = CacheService.getScriptCache();
  const k = key + ':' + dataVer_();
  try { const hit = c.get(k); if (hit) return JSON.parse(hit); } catch (e) { }
  const val = fn();
  try { const s = JSON.stringify(val); if (s.length < 95000) c.put(k, s, 600); } catch (e) { }
  return val;
}

function getSettings_() {
  return memo_('settings', function () {
    const c = CacheService.getScriptCache();
    try { const hit = c.get('settings'); if (hit) return JSON.parse(hit); } catch (e) { }
    const out = {};
    const sh = sheet_(SHEET.CD);
    if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) out[String(r[0]).trim()] = r[1]; });
    try { c.put('settings', JSON.stringify(out), 300); } catch (e) { }
    return out;
  });
}

function setSetting_(key, value, note) {
  try { CacheService.getScriptCache().remove('settings'); } catch (e) { }
  delete MEMO_['settings']; delete MEMO_['rows:' + SHEET.CD];
  const sh = sheet_(SHEET.CD);
  const data = rows_(SHEET.CD);
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === key) { sh.getRange(i + 2, 2).setValue(value); return; }
  }
  sh.getRange(sh.getLastRow() + 1, 1, 1, 3).setValues([[key, value, note || '']]);
}

function readProducts_() {
  return rows_(SHEET.SP).filter(function (r) {
    return String(r[SP.TEN]).trim() && String(r[SP.BAN]).trim().toLowerCase() !== 'không';
  }).map(function (r) {
    return {
      name: String(r[SP.TEN]).trim(),
      group: String(r[SP.NHOM]).trim(),
      size: String(r[SP.CO]).trim(),
      unit: String(r[SP.DV]).trim() || 'bịch',
      kgStd: Number(r[SP.KG]) || 0,
      aliases: String(r[SP.ALIAS] || '').trim()
    };
  });
}

function readCustomers_() {
  return rows_(SHEET.KH).filter(function (r) { return String(r[KH.TEN]).trim(); }).map(function (r) {
    return { name: String(r[KH.TEN]).trim(), phone: String(r[KH.SDT] || ''), address: String(r[KH.DC] || ''),
             opening: num_(r[KH.NO]), note: String(r[KH.GC] || ''), type: String(r[KH.LOAI] || '').trim() };
  });
}

/** Giá riêng từng nhà: {khách: {mặt hàng: giá}} */
function readOverrides_() {
  const sh = sheet_(SHEET.GR);
  const out = {};
  if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() < 2) return out;
  const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const head = v[0].map(function (h) { return String(h).trim(); });
  for (let i = 1; i < v.length; i++) {
    const c = String(v[i][0]).trim();
    if (!c) continue;
    for (let j = 1; j < head.length; j++) {
      const price = num_(v[i][j]);
      if (head[j] && head[j] !== 'Loại giá' && price > 0) { out[c] = out[c] || {}; out[c][head[j]] = price; }
    }
  }
  return out;
}

/** Bảng giá chung: {lists: ['Giá sỉ','Giá lẻ'], prices: {'Giá sỉ': {mặt hàng: giá}}} */
function readListPrices_() {
  const sh = sheet_(SHEET.BGC);
  const out = { lists: [], prices: {} };
  if (!sh || sh.getLastColumn() < 2) return out;
  const v = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), sh.getLastColumn()).getValues();
  const head = v[0].map(function (h) { return String(h).trim(); });
  for (let j = 1; j < head.length; j++) if (head[j]) { out.lists.push(head[j]); out.prices[head[j]] = {}; }
  for (let i = 1; i < v.length; i++) {
    let prod = String(v[i][0]).trim();
    if (!prod || prod.indexOf(ADD_MARK) === 0) continue;
    if (prod.indexOf(GROUP_MARK.trim()) === 0) prod = groupKey_(prod.replace(GROUP_MARK.trim(), '').trim());
    for (let j = 1; j < head.length; j++) {
      const price = num_(v[i][j]);
      if (head[j] && price > 0) out.prices[head[j]][prod] = price;
    }
  }
  // Nhóm túi: dòng nhóm còn trống mà có cỡ đã điền giá → dùng giá đó cho cả nhóm
  const gp = groupPricedMap_();
  readProducts_().forEach(function (p) {
    if (!gp[p.group]) return;
    const key = groupKey_(p.group);
    out.lists.forEach(function (l) { if (!out.prices[l][key] && out.prices[l][p.name]) out.prices[l][key] = out.prices[l][p.name]; });
  });
  return out;
}

function logPrice_(rows) {
  if (!rows.length) return;
  const sh = sheet_(SHEET.LS);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 7).setValues(rows);
}

/** Đặt/xóa giá riêng của một nhà. Giá 0 hoặc rỗng = bỏ giá riêng (dùng lại bảng giá chung). */
function setOverrides_(customer, prices, user) {
  customer = String(customer || '').trim();
  if (!customer) throw new Error('Thiếu tên khách.');
  const sh = sheet_(SHEET.GR);
  const lastCol = Math.max(1, sh.getLastColumn());
  const head = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
  const names = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]).trim(); }) : [];
  let row = names.indexOf(customer);
  const now = new Date();
  const log = [];
  Object.keys(prices).forEach(function (prod) {
    const price = Math.round(num_(prices[prod]));
    let col = head.indexOf(prod);
    if (col < 0) {
      if (!(price > 0)) return;
      col = head.length; head.push(prod);
      sh.getRange(1, col + 1).setValue(prod).setFontWeight('bold').setBackground('#e8f0fe');
    }
    if (row < 0) {
      if (!(price > 0)) return;
      row = names.length; names.push(customer);
      sh.getRange(row + 2, 1).setValue(customer);
    }
    const cell = sh.getRange(row + 2, col + 1);
    const old = num_(cell.getValue());
    if (price > 0) { if (old !== price) { cell.setValue(price); log.push([now, user || '', 'Giá riêng', prod, customer, old || '', price]); } }
    else if (old) { cell.setValue(''); log.push([now, user || '', 'Bỏ giá riêng', prod, customer, old, '']); }
  });
  logPrice_(log);
}

/** Sửa từng ô của bảng giá chung: changes = [{product, list, price}] */
function setListPrices_(changes, user) {
  const sh = sheet_(SHEET.BGC);
  const v = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), Math.max(2, sh.getLastColumn())).getValues();
  const head = v[0].map(function (h) { return String(h).trim(); });
  const prods = v.map(function (r) { const n = String(r[0]).trim(); return n.indexOf(GROUP_MARK.trim()) === 0 ? groupKey_(n.replace(GROUP_MARK.trim(), '').trim()) : n; });
  const now = new Date(), log = [];
  (changes || []).forEach(function (c) {
    const i = prods.indexOf(c.product), j = head.indexOf(c.list);
    if (i < 1 || j < 1) return;
    const price = Math.round(num_(c.price));
    const old = num_(v[i][j]);
    if (old === price) return;
    sh.getRange(i + 1, j + 1).setValue(price > 0 ? price : '');
    log.push([now, user || '', 'Bảng giá chung', c.product, c.list, old || '', price || '']);
  });
  logPrice_(log);
  return log.length;
}

/** Tăng/giảm đồng loạt: cộng delta vào các mặt hàng đã chọn, ở mọi loại giá đã chọn (và giá riêng nếu chọn). */
function adjustPrices_(p) {
  const products = p.products || [];
  const delta = Math.round(num_(p.delta));
  if (!products.length) throw new Error('Chưa chọn mặt hàng nào.');
  if (!delta) throw new Error('Chưa nhập số tiền tăng/giảm.');
  const now = new Date(), log = [], user = String(p.user || '');
  let skipped = 0;

  const sh = sheet_(SHEET.BGC);
  const nr = Math.max(1, sh.getLastRow()), nc = Math.max(2, sh.getLastColumn());
  const v = sh.getRange(1, 1, nr, nc).getValues();
  const head = v[0].map(function (h) { return String(h).trim(); });
  const lists = (p.lists && p.lists.length) ? p.lists : head.slice(1).filter(String);
  for (let i = 1; i < v.length; i++) {
    let prod = String(v[i][0]).trim();
    if (prod.indexOf(GROUP_MARK.trim()) === 0) prod = groupKey_(prod.replace(GROUP_MARK.trim(), '').trim());
    if (products.indexOf(prod) < 0) continue;
    for (let j = 1; j < head.length; j++) {
      if (lists.indexOf(head[j]) < 0) continue;
      const old = num_(v[i][j]);
      if (!(old > 0)) continue;
      const nw = old + delta;
      if (nw <= 0) { skipped++; continue; }
      v[i][j] = nw;
      log.push([now, user, 'Tăng/giảm ' + (delta > 0 ? '+' : '') + delta, prod, head[j], old, nw]);
    }
  }
  if (log.length) sh.getRange(1, 1, nr, nc).setValues(v);

  let nOver = 0;
  if (p.includeOverrides !== false) {
    const gr = sheet_(SHEET.GR);
    if (gr.getLastRow() > 1 && gr.getLastColumn() > 1) {
      const gnr = gr.getLastRow(), gnc = gr.getLastColumn();
      const g = gr.getRange(1, 1, gnr, gnc).getValues();
      const gh = g[0].map(function (h) { return String(h).trim(); });
      for (let i = 1; i < g.length; i++) {
        const cust = String(g[i][0]).trim();
        if (!cust) continue;
        for (let j = 1; j < gh.length; j++) {
          if (products.indexOf(gh[j]) < 0) continue;
          const old = num_(g[i][j]);
          if (!(old > 0)) continue;
          const nw = old + delta;
          if (nw <= 0) { skipped++; continue; }
          g[i][j] = nw; nOver++;
          log.push([now, user, 'Tăng/giảm ' + (delta > 0 ? '+' : '') + delta, gh[j], cust + ' (giá riêng)', old, nw]);
        }
      }
      if (nOver) gr.getRange(1, 1, gnr, gnc).setValues(g);
    }
  }
  logPrice_(log);
  return { ok: true, changed: log.length, overrides: nOver, skipped: skipped };
}

function priceLog_(limit) {
  const rows = rows_(SHEET.LS);
  return rows.slice(-(limit || 40)).reverse().map(function (r) {
    return { time: isDate_(r[0]) ? Utilities.formatDate(r[0], TZ, 'dd/MM/yyyy HH:mm') : String(r[0]), user: String(r[1]), kind: String(r[2]),
             product: String(r[3]), target: String(r[4]), old: num_(r[5]), price: num_(r[6]) };
  });
}

/** Thêm khách mới hoặc sửa SĐT/địa chỉ/loại giá của khách cũ. */
function syncGrType_(name, type) {
  const gr = sheet_(SHEET.GR);
  if (!gr || gr.getLastRow() < 2 || String(gr.getRange(1, 2).getValue()).trim() !== 'Loại giá') return;
  const col = gr.getRange(2, 1, gr.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < col.length; i++) if (String(col[i][0]).trim() === name) { gr.getRange(i + 2, 2).setValue(type); return; }
}

function setCustomer_(p) {
  const name = String(p.name || '').trim();
  if (!name) throw new Error('Thiếu tên khách.');
  const sh = sheet_(SHEET.KH);
  const data = rows_(SHEET.KH);
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][KH.TEN]).trim() === name) {
      if (p.isNew) throw new Error('Đã có khách tên "' + name + '".');
      if (p.phone !== undefined) sh.getRange(i + 2, KH.SDT + 1).setValue(p.phone);
      if (p.address !== undefined) sh.getRange(i + 2, KH.DC + 1).setValue(p.address);
      if (p.type !== undefined) { sh.getRange(i + 2, KH.LOAI + 1).setValue(p.type); syncGrType_(name, p.type); }
      return { ok: true };
    }
  }
  sh.getRange(sh.getLastRow() + 1, 1, 1, 6).setValues([[name, p.phone || '', p.address || '', Math.round(num_(p.opening)), 'Thêm từ app ' + nowStr_(), p.type || '']]);
  return { ok: true, added: true };
}

function ensureCustomer_(name, type) {
  const list = readCustomers_();
  if (list.some(function (c) { return c.name === name; })) return false;
  const sh = sheet_(SHEET.KH);
  sh.getRange(sh.getLastRow() + 1, 1, 1, 6).setValues([[name, '', '', 0, 'Thêm từ app ' + nowStr_(), type || DEFAULT_LIST]]);
  return true;
}

function initData_() {
  const s = getSettings_();
  const d = cached_('debts', debts_);
  const lp = readListPrices_();
  const balances = {};
  d.list.forEach(function (c) { balances[c.name] = c.balance; });
  return {
    shop: s['Tên xưởng'] || '',
    users: userNames_(),
    editors: editorNames_(),
    products: readProducts_(),
    customers: readCustomers_().map(function (c) { return { name: c.name, phone: c.phone, address: c.address, type: c.type }; }),
    priceLists: lp.lists,
    listPrices: lp.prices,
    overrides: readOverrides_(),
    balances: balances,
    today: todayStr_()
  };
}

/* ============================ AI: NGHE GHI ÂM ============================ */

function parseVoice_(p) {
  const t0 = Date.now();
  const date = validDate_(p.date) || todayStr_();
  let audioId = '';
  let aiAudio;

  if (p.audioId) {
    // Cho AI nghe lại bản ghi âm đã lưu (không cần nói lại)
    const f = DriveApp.getFileById(String(p.audioId));
    if (!inRoot_(f)) throw new Error('Không được mở file này.');
    audioId = f.getId();
    if (p.wav && p.wav.base64) aiAudio = { base64: p.wav.base64, mime: 'audio/wav' };
    else { const b = f.getBlob(); aiAudio = { base64: Utilities.base64Encode(b.getBytes()), mime: cleanMime_(b.getContentType()) || 'audio/mp4' }; }
  } else {
    if (!p.audio || !p.audio.base64) throw new Error('Không nhận được ghi âm.');
    // 1) Cất ghi âm gốc vào Drive trước – có lỗi AI thì vẫn còn file để nghe lại
    const mime = cleanMime_(p.audio.mime) || 'audio/mp4';
    const blob = Utilities.newBlob(Utilities.base64Decode(p.audio.base64), mime,
      'ghi-am ' + Utilities.formatDate(new Date(), TZ, 'HH-mm-ss') + '.' + extOf_(mime));
    audioId = dayFolder_(date).createFile(blob).getId();
    // 2) Gửi cho AI (ưu tiên bản WAV đã chuyển sẵn trên điện thoại)
    aiAudio = (p.wav && p.wav.base64) ? { base64: p.wav.base64, mime: 'audio/wav' } : { base64: p.audio.base64, mime: mime };
  }

  const t1 = Date.now();
  let ai;
  try {
    ai = askGeminiForEntry_(aiAudio, date);
  } catch (e) {
    return { audioId: audioId, aiError: e.message, draft: null, timing: { save: t1 - t0, ai: Date.now() - t1, info: LAST_AI_ } };
  }
  const t2 = Date.now();
  const draft = toDraft_(ai, date);
  return { audioId: audioId, draft: draft, timing: { save: t1 - t0, ai: t2 - t1, after: Date.now() - t2, info: LAST_AI_ } };
}

/** Đọc chữ (nói qua bàn phím điện thoại hoặc gõ tay) → phiếu nháp. Nhanh hơn nhiều so với gửi ghi âm. */
function parseText_(p) {
  const t0 = Date.now();
  const date = validDate_(p.date) || todayStr_();
  const text = String(p.text || '').trim();
  if (!text) throw new Error('Chưa có nội dung.');
  let ai;
  try {
    const out = geminiCall_([{ text: buildPrompt_(date).replace('Nghe đoạn ghi âm tiếng Việt', 'Đọc đoạn chữ tiếng Việt (do người nói đọc qua bàn phím điện thoại, có thể sai chính tả)') +
      '\n\nĐOẠN CHỮ:\n' + text }], true);
    ai = parseJsonLoose_(out);
  } catch (e) {
    return { aiError: e.message, draft: null, timing: { ai: Date.now() - t0, info: LAST_AI_ } };
  }
  const t1 = Date.now();
  const draft = toDraft_(ai, date);
  draft.transcript = text;
  return { draft: draft, timing: { ai: t1 - t0, after: Date.now() - t1, info: LAST_AI_ } };
}

function discard_(p) {
  (p.fileIds || []).forEach(function (id) {
    try { const f = DriveApp.getFileById(id); if (inRoot_(f)) f.setTrashed(true); } catch (e) { }
  });
  return { ok: true };
}

function buildPrompt_(date) {
  const products = readProducts_();
  const customers = readCustomers_().map(function (c) { return c.name; });
  const prodLines = products.map(function (p) {
    return '- "' + p.name + '" | nhóm: ' + p.group + ' | đơn vị: ' + p.unit +
      (p.kgStd ? ' | 1 ' + p.unit + ' = ' + p.kgStd + 'kg' : ' | mỗi bao nặng khác nhau, phải nghe số kg') +
      (p.aliases ? ' | còn gọi: ' + p.aliases : '');
  }).join('\n');

  return [
    'Bạn là người ghi sổ cho một xưởng sản xuất chun (dây thun) và túi bóng ở miền Bắc Việt Nam.',
    'Nghe đoạn ghi âm tiếng Việt và chuyển thành một phiếu ghi sổ dạng JSON. Hôm nay là ' + date + '.',
    '',
    'DANH SÁCH MẶT HÀNG (chỉ được dùng đúng các tên trong ngoặc kép):',
    prodLines,
    '',
    'DANH SÁCH KHÁCH ĐÃ CÓ (nếu người nói nhắc tới khách nào trong đây thì dùng ĐÚNG tên này):',
    customers.length ? customers.map(function (c) { return '- ' + c; }).join('\n') : '(chưa có khách nào)',
    '',
    'QUY TẮC:',
    '- Có 2 loại phiếu: "don_hang" (khách lấy hàng) và "thu_no" (khách trả tiền nợ, không lấy hàng).',
    '- "cân", "kí", "ký", "ki lô" = kg. "rưỡi" = ,5 (ví dụ "47 rưỡi" = 47.5). "phẩy 5" = .5.',
    '- Tiền: "nghìn"/"ngàn"/"k" = 1.000; "lít" = 100.000; "củ"/"triệu"/"tr" = 1.000.000; "2 triệu rưỡi" = 2.500.000.',
    '- "bịch" và "túi" khi nói về túi bóng là cùng một đơn vị.',
    '- Túi KHÔNG phân theo cỡ: "túi kính 30 42", "túi kính 32 40"… đều là "Túi kính". Chỉ chun mới có cỡ (1P, 1,5P…).',
    '- Chun bán theo bao, mỗi bao nặng khác nhau: ghi số kg TỪNG bao vào "kg_tung_bao" (ví dụ "3P 45, 47 rưỡi" → [45, 47.5]).',
    '  Nếu chỉ nói tổng (ví dụ "3 bao 140 cân") thì so_luong = 3, kg = 140, kg_tung_bao = [].',
    '- Túi: ghi so_luong = số bịch. Chỉ điền "kg" khi người nói nói rõ số cân khác chuẩn (ví dụ "1 bịch đóng đơn 20 cân" → kg = 20). Còn lại để kg = null.',
    '- KHÔNG đoán giá hàng. Chỉ ghi số tiền khách trả nếu người nói có nhắc.',
    '- Nếu khách trả hết, ghi tra_ngay = -1 (nghĩa là trả đủ). Không nhắc gì đến trả tiền thì tra_ngay = 0.',
    '- Nếu nói "hôm qua", "hôm kia" hoặc một ngày cụ thể thì điền "ngay" theo dạng YYYY-MM-DD, còn không thì để null.',
    '- Chỗ nào nghe không rõ hoặc không chắc (tên khách, cỡ hàng, số cân) thì ghi vào "khong_chac" bằng tiếng Việt ngắn gọn.',
    '',
    'TRẢ VỀ ĐÚNG MỘT ĐỐI TƯỢNG JSON, không thêm chữ nào khác:',
    '{',
    '  "loai": "don_hang" | "thu_no",',
    '  "khach": "tên khách",',
    '  "ngay": "YYYY-MM-DD" | null,',
    '  "dong": [ { "mat_hang": "tên đúng trong danh sách", "so_luong": số, "kg": số | null, "kg_tung_bao": [số, ...] } ],',
    '  "tra_ngay": số,',
    '  "so_tien_thu": số,',
    '  "ghi_chu": "ghi chú thêm nếu có",',
    '  "khong_chac": "những chỗ chưa chắc, hoặc chuỗi rỗng",',
    '  "loi_noi": "chép lại nguyên văn lời nói (nếu là đoạn chữ thì để chuỗi rỗng)"',
    '}'
  ].join('\n');
}

function askGeminiForEntry_(audio, date) {
  const text = geminiCall_([
    { text: buildPrompt_(date) },
    { inline_data: { mime_type: audio.mime, data: audio.base64 } }
  ], true);
  return parseJsonLoose_(text);
}

function geminiText_(prompt) {
  return geminiCall_([{ text: prompt }], false);
}

let LAST_AI_ = '';

function geminiCall_(parts, wantJson) {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!key) throw new Error('Chưa nhập khóa API Gemini (trên Sheet: menu Sổ bán hàng → Nhập khóa API Gemini).');
  const st = getSettings_();
  const main = String(st['Mô hình AI'] || 'gemini-2.5-flash').trim();
  const backup = String(st['Mô hình AI dự phòng'] || 'gemini-flash-lite-latest').trim();
  const cache = CacheService.getScriptCache();
  // Mô hình nào vừa bị quá tải thì né 10 phút, đi thẳng sang mô hình kia
  let models = [main, backup, main, backup].filter(function (m) { return m; });
  const mainDown = !!cache.get('down:' + main), backDown = !!cache.get('down:' + backup);
  if (mainDown && !backDown) models = [backup, backup, main];
  if (backDown && !mainDown) models = [main, main, backup];
  let lastErr = '';
  for (let i = 0; i < models.length; i++) {
    if (i >= 2) Utilities.sleep(700);
    const r = geminiOnce_(models[i], key, parts, wantJson);
    if (r.ok) { if (cache.get('down:' + models[i])) cache.remove('down:' + models[i]); return r.text; }
    lastErr = r.error;
    if (r.busy) { try { cache.put('down:' + models[i], '1', 600); } catch (e) { } }
    if (!r.retry) break;                 // lỗi không phải do quá tải → không thử lại
  }
  throw new Error(lastErr);
}

/** Các kiểu cấu hình thử lần lượt: ít suy nghĩ nhất trước (nhanh nhất). Kiểu nào chạy được thì nhớ cho lần sau. */
const AI_CFGS_ = ['budget0', 'low', 'json', 'none'];
function aiConfig_(cfg, wantJson) {
  const gc = {};
  if (wantJson && cfg !== 'none') gc.responseMimeType = 'application/json';
  if (cfg === 'minimal' || cfg === 'low') gc.thinkingConfig = { thinkingLevel: cfg };
  if (cfg === 'budget0') gc.thinkingConfig = { thinkingBudget: 0 };
  return Object.keys(gc).length ? gc : null;
}

/** Gọi một lần. Trả về {ok, text} hoặc {ok:false, error, retry}. */
function geminiOnce_(model, key, parts, wantJson) {
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent';
  const cache = CacheService.getScriptCache();
  const remembered = cache.get('aicfg:' + model);
  let order = AI_CFGS_.slice();
  if (remembered && order.indexOf(remembered) >= 0) order = order.slice(order.indexOf(remembered));
  let res, used = '';
  try {
    for (let k = 0; k < order.length; k++) {
      const body = { contents: [{ role: 'user', parts: parts }] };
      const gc = aiConfig_(order[k], wantJson);
      if (gc) body.generationConfig = gc;
      res = UrlFetchApp.fetch(url, {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body)
      });
      used = order[k];
      if (res.getResponseCode() !== 400) break;      // 400 = mô hình không nhận cấu hình này → thử kiểu sau
    }
  } catch (e) {
    return { ok: false, retry: true, busy: true, error: 'Không gọi được AI: ' + e.message };
  }
  const code = res.getResponseCode();
  const txt = res.getContentText();
  if (code === 200 && used !== remembered) { try { cache.put('aicfg:' + model, used, 21600); } catch (e) { } }
  LAST_AI_ = model + '/' + used;
  if (code !== 200) {
    let m = txt;
    try { m = JSON.parse(txt).error.message; } catch (e) { }
    let msg = 'AI báo lỗi (' + code + '): ' + String(m).slice(0, 200);
    if (code === 503 || code === 500 || code === 504) msg = 'Máy chủ AI của Google đang quá tải, đã thử lại mà chưa được. Đợi một lát rồi bấm "Cho AI nghe lại".';
    if (code === 429) msg = 'Đã dùng hết lượt AI cho phép (hạn mức). ' + String(m).slice(0, 200);
    if (code === 404) msg = 'Không tìm thấy mô hình "' + model + '". Sửa ô "Mô hình AI" trong trang CaiDat.';
    return { ok: false, retry: code >= 500 || code === 429 || code === 404, busy: code >= 500 || code === 429, error: msg };
  }
  const j = JSON.parse(txt);
  const cand = j.candidates && j.candidates[0];
  const out = cand && cand.content && cand.content.parts
    ? cand.content.parts.filter(function (p) { return !p.thought; }).map(function (p) { return p.text || ''; }).join('') : '';
  if (!out) return { ok: false, retry: true, error: 'AI không trả lời được đoạn ghi âm này.' };
  return { ok: true, text: out };
}

/** Đo tốc độ AI (gọi từ app để kiểm tra). */
function aiPing_() {
  const t = Date.now();
  const out = geminiCall_([{ text: 'Trả về JSON {"ok":true}' }], true);
  return { ms: Date.now() - t, info: LAST_AI_, out: String(out).slice(0, 60) };
}

function parseJsonLoose_(text) {
  let t = String(text).trim().replace(/^```(?:json)?/i, '').replace(/```$/, '').trim();
  try { return JSON.parse(t); } catch (e) { }
  const a = t.indexOf('{'), b = t.lastIndexOf('}');
  if (a >= 0 && b > a) return JSON.parse(t.slice(a, b + 1));
  throw new Error('AI trả lời sai định dạng.');
}

/** Đổi kết quả AI thành phiếu nháp cho app. */
function toDraft_(ai, date) {
  ai = ai || {};
  const products = readProducts_();
  const customers = readCustomers_().map(function (c) { return c.name; });
  const isPay = String(ai.loai || '').indexOf('thu') === 0;
  const cust = matchName_(ai.khach, customers);
  const unsure = [];
  if (ai.khong_chac) unsure.push(String(ai.khong_chac));

  const lines = [];
  (Array.isArray(ai.dong) ? ai.dong : []).forEach(function (d) {
    const prod = matchProduct_(d.mat_hang, products);
    if (!prod) { unsure.push('Không rõ mặt hàng "' + (d.mat_hang || '') + '"'); }
    const bags = (Array.isArray(d.kg_tung_bao) ? d.kg_tung_bao : []).map(num_).filter(function (x) { return x > 0; });
    let qty = num_(d.so_luong);
    let kg = d.kg === null || d.kg === undefined || d.kg === '' ? null : num_(d.kg);
    if (bags.length) { qty = bags.length; kg = round2_(bags.reduce(function (a, b) { return a + b; }, 0)); }
    if (prod && prod.kgStd && (kg === null || !(kg > 0))) kg = qty * prod.kgStd;
    lines.push({ product: prod ? prod.name : '', qty: qty || (bags.length || 0), kg: kg || 0, bags: bags });
  });

  let paid = num_(ai.tra_ngay);
  return {
    type: isPay ? 'payment' : 'order',
    date: validDate_(ai.ngay) || date,
    customer: cust.name,
    isNew: cust.isNew,
    lines: lines,
    paidAll: paid < 0,
    paid: paid < 0 ? 0 : paid,
    amount: num_(ai.so_tien_thu) || (isPay ? Math.max(0, paid) : 0),
    note: String(ai.ghi_chu || ''),
    transcript: String(ai.loi_noi || ''),
    unsure: unsure.join(' · ')
  };
}

function matchName_(raw, list) {
  const name = String(raw || '').trim();
  if (!name) return { name: '', isNew: false };
  const n = norm_(name);
  for (let i = 0; i < list.length; i++) if (norm_(list[i]) === n) return { name: list[i], isNew: false };
  // Chỉ bỏ chữ "nhà" ở đầu; chị/cô/anh… phải khớp đúng để không nhầm người
  const strip = function (s) { return norm_(s).replace(/^nha\s+/, ''); };
  const ns = strip(name);
  for (let i = 0; i < list.length; i++) if (strip(list[i]) === ns) return { name: list[i], isNew: false };
  return { name: name, isNew: true };
}

function matchProduct_(raw, products) {
  const n = norm_(raw);
  if (!n) return null;
  for (let i = 0; i < products.length; i++) if (norm_(products[i].name) === n) return products[i];
  const compact = function (s) { return norm_(s).replace(/[\s,.]/g, ''); };
  const c = compact(raw);
  for (let i = 0; i < products.length; i++) if (compact(products[i].name) === c) return products[i];
  return null;
}

/* ============================ LƯU PHIẾU ============================ */

function save_(p) {
  const e = p.entry || {};
  const customer = String(e.customer || '').trim();
  if (!customer) throw new Error('Chưa có tên khách.');
  const date = validDate_(e.date) || todayStr_();
  const user = String(e.user || '').trim();
  const isPay = e.type === 'payment';
  const now = new Date();
  const taken = {};
  rows_(isPay ? SHEET.TN : SHEET.DH).forEach(function (r) { taken[String(r[0])] = 1; });
  let id;
  do { id = (isPay ? 'TN' : 'DH') + Utilities.formatDate(now, TZ, 'yyMMdd-HHmmss') + '-' + ('00' + now.getMilliseconds()).slice(-3) + ('0' + Math.floor(Math.random() * 100)).slice(-2); } while (taken[id]);
  const folder = dayFolder_(date);
  const label = id + ' ' + customer;

  ensureCustomer_(customer, String(e.priceType || ''));

  // File: ghi âm + ảnh
  const fileIds = { audio: '', photos: [] };
  let audioCell = '';
  if (e.audioId) {
    try {
      const f = DriveApp.getFileById(e.audioId);
      if (inRoot_(f)) {
        f.setName(label + ' - ghi âm.' + (f.getName().split('.').pop() || 'm4a'));
        f.moveTo(folder);
        fileIds.audio = f.getId();
      }
    } catch (err) { /* file đã bị xóa */ }
  }
  (e.photos || []).forEach(function (ph, i) {
    if (!ph || !ph.base64) return;
    const mime = cleanMime_(ph.mime) || 'image/jpeg';
    const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(ph.base64), mime,
      label + ' - ảnh ' + (i + 1) + '.' + extOf_(mime)));
    fileIds.photos.push(f.getId());
  });
  const photoCell = '';

  const dateVal = toDate_(date);
  const transcript = String(e.transcript || '');
  const note = String(e.note || '');

  if (isPay) {
    const amount = Math.round(num_(e.amount));
    if (!(amount > 0)) throw new Error('Số tiền thu phải lớn hơn 0.');
    const sh = sheet_(SHEET.TN);
    const row = [id, dateVal, customer, amount, user, OK, audioCell, photoCell, transcript, note, now, JSON.stringify(fileIds)];
    const at = sh.getLastRow() + 1;
    sh.getRange(at, 1, 1, row.length).setValues([row]);
    relink_(sh, at, TN.AUDIO + 1, TN.ANH + 1, fileIds);
    return { ok: true, id: id, summary: customer + ' trả ' + fmtMoney_(amount) };
  }

  // Đơn hàng
  const products = readProducts_();
  const lines = (e.lines || []).map(function (l) {
    const prod = products.filter(function (x) { return x.name === l.product; })[0];
    if (!prod) throw new Error('Mặt hàng không có trong danh sách: ' + l.product);
    const bags = (l.bags || []).map(num_).filter(function (x) { return x > 0; });
    const kg = round2_(bags.length ? bags.reduce(function (a, b) { return a + b; }, 0) : num_(l.kg));
    const qty = bags.length ? bags.length : num_(l.qty);
    const price = Math.round(num_(l.price));
    if (!(kg > 0)) throw new Error('Thiếu số kg cho ' + prod.name + '.');
    if (!(price > 0)) throw new Error('Thiếu giá/kg cho ' + prod.name + '.');
    return { product: prod.name, unit: prod.unit, qty: qty, kg: kg, price: price, money: Math.round(kg * price), bags: bags };
  });
  if (!lines.length) throw new Error('Phiếu chưa có mặt hàng nào.');

  const total = lines.reduce(function (a, l) { return a + l.money; }, 0);
  const totalKg = round2_(lines.reduce(function (a, l) { return a + l.kg; }, 0));
  const paid = e.paidAll ? total : Math.round(num_(e.paid));
  const detail = lines.map(function (l) {
    return l.product + ': ' + fmtNum_(l.qty) + ' ' + l.unit + (l.bags.length ? ' (' + l.bags.map(fmtNum_).join(' + ') + ')' : '') +
      ' = ' + fmtNum_(l.kg) + 'kg × ' + fmtMoney_(l.price);
  }).join('\n');

  const dh = sheet_(SHEET.DH);
  const row = [id, dateVal, customer, user, detail, totalKg, total, paid, total - paid, OK, audioCell, photoCell, transcript, note, now, JSON.stringify(fileIds)];
  const at = dh.getLastRow() + 1;
  dh.getRange(at, 1, 1, row.length).setValues([row]);
  relink_(dh, at, DH.AUDIO + 1, DH.ANH + 1, fileIds);

  const ct = sheet_(SHEET.CT);
  const ctRows = lines.map(function (l) {
    return [id, dateVal, customer, l.product, l.qty, l.unit, l.kg, l.price, l.money, l.bags.map(fmtNum_).join(' + '), OK];
  });
  ct.getRange(ct.getLastRow() + 1, 1, ctRows.length, ctRows[0].length).setValues(ctRows);

  // Lưu giá mới vào bảng giá của nhà này
  if (p.savePrices && Object.keys(p.savePrices).length) setOverrides_(customer, p.savePrices, user);

  return { ok: true, id: id, total: total, paid: paid,
           summary: customer + ': ' + fmtMoney_(total) + (total - paid > 0 ? ', ghi nợ ' + fmtMoney_(total - paid) : ', đã trả đủ') };
}

/* ============================ QUYỀN · SỬA · HOÀN TÁC ============================ */

function isEditor_(user) {
  return editorNames_().indexOf(String(user || '').trim()) >= 0;
}

/** Tìm phiếu theo mã: trả về {isPay, sheetName, sh, rowIndex(1-based), row} */
function findEntry_(id) {
  const isPay = String(id).indexOf('TN') === 0;
  const name = isPay ? SHEET.TN : SHEET.DH;
  const sh = sheet_(name);
  const n = sh.getLastRow();
  if (n < 2) return null;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      const row = sh.getRange(i + 2, 1, 1, sh.getLastColumn()).getValues()[0];
      return { isPay: isPay, name: name, sh: sh, r: i + 2, row: row };
    }
  }
  return null;
}

/** Người thường: chỉ phiếu của chính mình, ghi trong hôm nay. Hồng/Hùng (danh sách trong CaiDat): mọi phiếu. */
function checkCanModify_(f, user, action) {
  if (isEditor_(user)) return;
  const who = String(f.row[f.isPay ? TN.NGUOI : DH.NGUOI] || '').trim();
  const tao = f.row[f.isPay ? TN.TAO : DH.TAO];
  const today = todayStr_();
  const createdToday = isDate_(tao) ? dateStr_(tao) === today : false;
  if (who !== String(user || '').trim() || !createdToday) {
    const eds = editorNames_().join(' hoặc ');
    throw new Error('Bạn chỉ được ' + action + ' phiếu của chính mình ghi trong hôm nay. Phiếu này nhờ ' + (eds || 'người quản lý') + ' ' + action + '.');
  }
}

function snapshot_(f) {
  const snap = { isPay: f.isPay, row: f.row.slice(0, f.isPay ? TN.GHICHU + 1 : DH.GHICHU + 1) };
  if (!f.isPay) snap.ct = rows_(SHEET.CT).filter(function (r) { return String(r[CT.ID]) === String(f.row[0]); });
  return JSON.stringify(snap);
}

function logEdit_(user, action, f, content, snap) {
  const sh = sheet_(SHEET.LSS) || ensureSheet_(ss_(), SHEET.LSS, HEADERS.LichSuSua);
  sh.getRange(sh.getLastRow() + 1, 1, 1, 8).setValues([[new Date(), user || '', action, String(f.row[0]), String(f.row[f.isPay ? TN.KHACH : DH.KHACH] || ''), content, snap || '', '']]);
}

function cancel_(p) {
  const id = String(p.id || '');
  const who = String(p.user || '');
  const f = findEntry_(id);
  if (!f) throw new Error('Không tìm thấy phiếu ' + id);
  checkCanModify_(f, who, 'hủy');
  const snap = snapshot_(f);
  const ttCol = f.isPay ? TN.TT : DH.TT;
  const noteCol = f.isPay ? TN.GHICHU : DH.GHICHU;
  f.sh.getRange(f.r, ttCol + 1).setValue(HUY);
  const old = String(f.row[noteCol] || '');
  f.sh.getRange(f.r, noteCol + 1).setValue((old ? old + ' | ' : '') + 'Hủy bởi ' + who + ' lúc ' + nowStr_());
  if (!f.isPay) setCtStatus_(id, HUY);
  const money = f.isPay ? num_(f.row[TN.TIEN]) : num_(f.row[DH.TIEN]);
  logEdit_(who, 'Hủy phiếu', f, (f.isPay ? 'Thu nợ ' : 'Đơn ') + fmtMoney_(money) + ' ngày ' + dateStr_(f.row[1]), snap);
  return { ok: true };
}

function setCtStatus_(id, st) {
  const cs = sheet_(SHEET.CT);
  rows_(SHEET.CT).forEach(function (r, j) { if (String(r[CT.ID]) === id) cs.getRange(j + 2, CT.TT + 1).setValue(st); });
}

/** Tính lại các dòng hàng (giống lúc ghi sổ). */
function buildLines_(raw) {
  const products = readProducts_();
  const all = allProductRows_();
  return (raw || []).map(function (l) {
    const prod = products.filter(function (x) { return x.name === l.product; })[0] ||
                 all.filter(function (x) { return x.name === l.product; }).map(function (x) { return { name: x.name, unit: x.unit }; })[0];
    if (!prod) throw new Error('Mặt hàng không có trong danh sách: ' + l.product);
    const bags = (l.bags || []).map(num_).filter(function (x) { return x > 0; });
    const kg = round2_(bags.length ? bags.reduce(function (a, b) { return a + b; }, 0) : num_(l.kg));
    const qty = bags.length ? bags.length : num_(l.qty);
    const price = Math.round(num_(l.price));
    if (!(kg > 0)) throw new Error('Thiếu số kg cho ' + prod.name + '.');
    if (!(price > 0)) throw new Error('Thiếu giá/kg cho ' + prod.name + '.');
    return { product: prod.name, unit: prod.unit, qty: qty, kg: kg, price: price, money: Math.round(kg * price), bags: bags };
  });
}

/** Sửa phiếu (chỉ người trong danh sách "Người được sửa phiếu cũ"). Ghi lại dữ liệu cũ để hoàn tác. */
function edit_(p) {
  const id = String(p.id || ''), who = String(p.user || '');
  if (!isEditor_(who)) throw new Error('Chỉ ' + editorNames_().join(' hoặc ') + ' được sửa phiếu.');
  const f = findEntry_(id);
  if (!f) throw new Error('Không tìm thấy phiếu ' + id);
  const e = p.entry || {};
  const customer = String(e.customer || '').trim();
  if (!customer) throw new Error('Chưa có tên khách.');
  const date = validDate_(e.date) || dateStr_(f.row[1]);
  ensureCustomer_(customer, '');
  const snap = snapshot_(f);
  const stamp = 'Sửa bởi ' + who + ' lúc ' + nowStr_();
  if (f.isPay) {
    const amount = Math.round(num_(e.amount));
    if (!(amount > 0)) throw new Error('Số tiền thu phải lớn hơn 0.');
    const old = String(f.row[TN.GHICHU] || '');
    f.sh.getRange(f.r, TN.NGAY + 1, 1, 3).setValues([[toDate_(date), customer, amount]]);
    f.sh.getRange(f.r, TN.GHICHU + 1).setValue((e.note !== undefined ? String(e.note) : old) + ' | ' + stamp);
    logEdit_(who, 'Sửa phiếu', f, 'Thu nợ ' + fmtMoney_(num_(f.row[TN.TIEN])) + ' → ' + fmtMoney_(amount) + (customer !== String(f.row[TN.KHACH]) ? ' · khách ' + f.row[TN.KHACH] + ' → ' + customer : ''), snap);
    return { ok: true, summary: customer + ' trả ' + fmtMoney_(amount) };
  }
  const lines = buildLines_(e.lines);
  if (!lines.length) throw new Error('Phiếu chưa có mặt hàng nào.');
  const total = lines.reduce(function (a, l) { return a + l.money; }, 0);
  const totalKg = round2_(lines.reduce(function (a, l) { return a + l.kg; }, 0));
  const paid = e.paidAll ? total : Math.round(num_(e.paid));
  const detail = lines.map(function (l) {
    return l.product + ': ' + fmtNum_(l.qty) + ' ' + l.unit + (l.bags.length ? ' (' + l.bags.map(fmtNum_).join(' + ') + ')' : '') + ' = ' + fmtNum_(l.kg) + 'kg × ' + fmtMoney_(l.price);
  }).join('\n');
  const dateVal = toDate_(date);
  f.sh.getRange(f.r, DH.NGAY + 1, 1, 2).setValues([[dateVal, customer]]);
  f.sh.getRange(f.r, DH.CHITIET + 1, 1, 6).setValues([[detail, totalKg, total, paid, total - paid, OK]]);
  const old = String(f.row[DH.GHICHU] || '');
  f.sh.getRange(f.r, DH.GHICHU + 1).setValue((e.note !== undefined ? String(e.note) : old) + ' | ' + stamp);
  replaceCt_(id, lines.map(function (l) {
    return [id, dateVal, customer, l.product, l.qty, l.unit, l.kg, l.price, l.money, l.bags.map(fmtNum_).join(' + '), OK];
  }));
  logEdit_(who, 'Sửa phiếu', f, 'Đơn ' + fmtMoney_(num_(f.row[DH.TIEN])) + ' → ' + fmtMoney_(total) +
    (customer !== String(f.row[DH.KHACH]) ? ' · khách ' + f.row[DH.KHACH] + ' → ' + customer : '') +
    (date !== dateStr_(f.row[DH.NGAY]) ? ' · ngày ' + dateStr_(f.row[DH.NGAY]) + ' → ' + date : ''), snap);
  return { ok: true, summary: customer + ': ' + fmtMoney_(total) };
}

/** Xóa các dòng ChiTiet của phiếu rồi ghi các dòng mới. */
function replaceCt_(id, newRows) {
  const cs = sheet_(SHEET.CT);
  const data = rows_(SHEET.CT);
  for (let j = data.length - 1; j >= 0; j--) if (String(data[j][CT.ID]) === id) cs.deleteRow(j + 2);
  MEMO_ = {};
  if (newRows.length) cs.getRange(cs.getLastRow() + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
}

function history_(p) {
  const sh = sheet_(SHEET.LSS);
  if (!sh || sh.getLastRow() < 2) return [];
  const n = sh.getLastRow() - 1;
  const v = sh.getRange(2, 1, n, 8).getValues();
  const out = [];
  for (let i = v.length - 1; i >= 0 && out.length < (p.limit || 50); i--) {
    const r = v[i];
    out.push({ row: i + 2, time: isDate_(r[0]) ? Utilities.formatDate(r[0], TZ, 'dd/MM/yyyy HH:mm') : String(r[0]), user: String(r[1]), action: String(r[2]),
               id: String(r[3]), customer: String(r[4]), content: String(r[5]), canUndo: !!r[6] && !r[7], undone: String(r[7] || '') });
  }
  return out;
}

/** Hoàn tác một lần sửa/hủy: trả phiếu về đúng dữ liệu trước đó. */
function undo_(p) {
  const who = String(p.user || '');
  if (!isEditor_(who)) throw new Error('Chỉ ' + editorNames_().join(' hoặc ') + ' được hoàn tác.');
  const sh = sheet_(SHEET.LSS);
  const r = Number(p.row);
  if (!(r >= 2) || r > sh.getLastRow()) throw new Error('Không tìm thấy dòng lịch sử.');
  const h = sh.getRange(r, 1, 1, 8).getValues()[0];
  if (h[7]) throw new Error('Thao tác này đã được hoàn tác rồi.');
  if (!h[6]) throw new Error('Thao tác này không hoàn tác được.');
  const snap = JSON.parse(h[6]);
  const id = String(h[3]);
  const f = findEntry_(id);
  if (!f) throw new Error('Không tìm thấy phiếu ' + id);
  const fixDate = function (x) { return (typeof x === 'string' && /^\d{4}-\d{2}-\d{2}T/.test(x)) ? new Date(x) : x; };
  const row = snap.row.map(fixDate);
  if (f.isPay) {
    f.sh.getRange(f.r, 1, 1, TN.TT + 1).setValues([row.slice(0, TN.TT + 1)]);
    f.sh.getRange(f.r, TN.GHICHU + 1).setValue(row[TN.GHICHU] || '');
  } else {
    f.sh.getRange(f.r, 1, 1, DH.TT + 1).setValues([row.slice(0, DH.TT + 1)]);
    f.sh.getRange(f.r, DH.GHICHU + 1).setValue(row[DH.GHICHU] || '');
    replaceCt_(id, (snap.ct || []).map(function (cr) { return cr.map(fixDate); }));
  }
  sh.getRange(r, 8).setValue('Đã hoàn tác bởi ' + who + ' lúc ' + nowStr_());
  logEdit_(who, 'Hoàn tác', f, 'Hoàn tác "' + h[2] + '" lúc ' + (isDate_(h[0]) ? Utilities.formatDate(h[0], TZ, 'dd/MM HH:mm') : h[0]) + ' của ' + h[1], '');
  return { ok: true };
}

/* ============================ BÁO CÁO ============================ */

function linesById_() {
  return memo_('linesById', function () {
    const m = {};
    rows_(SHEET.CT).forEach(function (r) {
      const id = String(r[CT.ID]); if (!id) return;
      const bags = String(r[CT.KGBAO] || '').split('+').map(num_).filter(function (x) { return x > 0; });
      (m[id] = m[id] || []).push({ product: String(r[CT.MH]).trim(), qty: num_(r[CT.SL]), unit: String(r[CT.DV] || ''), kg: num_(r[CT.KG]), price: num_(r[CT.GIA]), bags: bags });
    });
    return m;
  });
}

function orders_() {
  const lines = linesById_();
  return rows_(SHEET.DH).filter(function (r) { return r[DH.ID]; }).map(function (r) {
    return {
      lines: lines[String(r[DH.ID])] || [], createdDate: isDate_(r[DH.TAO]) ? dateStr_(r[DH.TAO]) : '',
      kind: 'order', id: String(r[DH.ID]), date: dateStr_(r[DH.NGAY]), customer: String(r[DH.KHACH]).trim(),
      user: String(r[DH.NGUOI] || ''), detail: String(r[DH.CHITIET] || ''), kg: num_(r[DH.KG]), total: num_(r[DH.TIEN]),
      paid: num_(r[DH.TRA]), debt: num_(r[DH.NO]), status: String(r[DH.TT] || OK), transcript: String(r[DH.LOI] || ''),
      note: String(r[DH.GHICHU] || ''), created: timeStr_(r[DH.TAO]), createdMs: msOf_(r[DH.TAO]), files: parseFiles_(r[DH.FILES])
    };
  });
}

function payments_() {
  return rows_(SHEET.TN).filter(function (r) { return r[TN.ID]; }).map(function (r) {
    return {
      createdDate: isDate_(r[TN.TAO]) ? dateStr_(r[TN.TAO]) : '',
      kind: 'payment', id: String(r[TN.ID]), date: dateStr_(r[TN.NGAY]), customer: String(r[TN.KHACH]).trim(),
      user: String(r[TN.NGUOI] || ''), amount: num_(r[TN.TIEN]), status: String(r[TN.TT] || OK),
      transcript: String(r[TN.LOI] || ''), note: String(r[TN.GHICHU] || ''), created: timeStr_(r[TN.TAO]),
      createdMs: msOf_(r[TN.TAO]), files: parseFiles_(r[TN.FILES])
    };
  });
}

function day_(date) {
  date = validDate_(date) || todayStr_();
  const orders = orders_().filter(function (o) { return o.date === date; });
  const pays = payments_().filter(function (p) { return p.date === date; });
  const byProd = {};
  rows_(SHEET.CT).forEach(function (r) {
    if (dateStr_(r[CT.NGAY]) !== date || String(r[CT.TT] || OK) !== OK) return;
    const k = String(r[CT.MH]);
    byProd[k] = byProd[k] || { product: k, unit: String(r[CT.DV]), qty: 0, kg: 0, money: 0 };
    byProd[k].qty += num_(r[CT.SL]); byProd[k].kg += num_(r[CT.KG]); byProd[k].money += num_(r[CT.TIEN]);
  });
  const okO = orders.filter(function (o) { return o.status === OK; });
  const okP = pays.filter(function (p) { return p.status === OK; });
  const sum = function (arr, f) { return arr.reduce(function (a, x) { return a + x[f]; }, 0); };
  const entries = orders.concat(pays).sort(function (a, b) { return b.createdMs - a.createdMs; });
  return {
    date: date,
    totals: {
      orders: okO.length, kg: round2_(sum(okO, 'kg')), sales: sum(okO, 'total'),
      paidNow: sum(okO, 'paid'), collected: sum(okP, 'amount'), newDebt: sum(okO, 'debt')
    },
    products: Object.keys(byProd).map(function (k) { const x = byProd[k]; x.kg = round2_(x.kg); return x; })
      .sort(function (a, b) { return a.product.localeCompare(b.product, 'vi'); }),
    entries: entries
  };
}

/** Báo cáo trong khoảng ngày [from, to]: tổng, mặt hàng bán chạy, theo tháng, theo ngày, khách mua nhiều. */
function report_(p) {
  const from = validDate_(p.from), to = validDate_(p.to);
  if (!from || !to) throw new Error('Khoảng ngày không hợp lệ.');
  const inR = function (d) { return d >= from && d <= to; };
  const active = readProducts_();
  const info = {}; active.forEach(function (x) { info[x.name] = x; });
  // Tên cũ (vd "Túi kính 30x42" trước khi bỏ cỡ) → gộp về mặt hàng hiện tại
  const canon = function (n) {
    if (info[n]) return n;
    const m = active.filter(function (x) { return n.toLowerCase().indexOf(x.name.toLowerCase() + ' ') === 0; })[0];
    return m ? m.name : n;
  };
  const T = { orders: 0, sales: 0, kg: 0, paidNow: 0, newDebt: 0, collected: 0 };
  const custs = {}, prods = {}, months = {}, days = {}, groups = {};
  orders_().forEach(function (o) {
    if (o.status !== OK || !inR(o.date)) return;
    T.orders++; T.sales += o.total; T.kg += o.kg; T.paidNow += o.paid; T.newDebt += o.debt;
    custs[o.customer] = custs[o.customer] || { name: o.customer, sales: 0, kg: 0, orders: 0 };
    custs[o.customer].sales += o.total; custs[o.customer].kg += o.kg; custs[o.customer].orders++;
    days[o.date] = days[o.date] || { date: o.date, sales: 0, kg: 0 };
    days[o.date].sales += o.total; days[o.date].kg += o.kg;
  });
  payments_().forEach(function (x) { if (x.status === OK && inR(x.date)) T.collected += x.amount; });
  rows_(SHEET.CT).forEach(function (r) {
    const d = dateStr_(r[CT.NGAY]);
    if (String(r[CT.TT] || OK) !== OK || !inR(d)) return;
    const name = canon(String(r[CT.MH]).trim());
    const kg = num_(r[CT.KG]), money = num_(r[CT.TIEN]), qty = num_(r[CT.SL]);
    const g = info[name] ? info[name].group : (name.toLowerCase().indexOf('chun') === 0 ? 'Chun' : 'Túi');
    prods[name] = prods[name] || { product: name, group: g, unit: String(r[CT.DV] || ''), qty: 0, kg: 0, money: 0 };
    prods[name].qty += qty; prods[name].kg += kg; prods[name].money += money;
    groups[g] = groups[g] || { group: g, kg: 0, money: 0 };
    groups[g].kg += kg; groups[g].money += money;
    const mo = d.slice(0, 7);
    months[mo] = months[mo] || { month: mo, kg: 0, money: 0, prods: {} };
    months[mo].kg += kg; months[mo].money += money;
    months[mo].prods[name] = months[mo].prods[name] || { product: name, kg: 0, money: 0 };
    months[mo].prods[name].kg += kg; months[mo].prods[name].money += money;
  });
  const r2 = function (x) { return Math.round(x * 100) / 100; };
  T.kg = r2(T.kg);
  return {
    from: from, to: to, totals: T,
    products: Object.keys(prods).map(function (k) { const x = prods[k]; x.kg = r2(x.kg); return x; }).sort(function (a, b) { return b.kg - a.kg; }),
    groups: Object.keys(groups).map(function (k) { const x = groups[k]; x.kg = r2(x.kg); return x; }),
    months: Object.keys(months).sort().map(function (k) {
      const m = months[k];
      const top = Object.keys(m.prods).map(function (n) { const x = m.prods[n]; x.kg = r2(x.kg); return x; }).sort(function (a, b) { return b.kg - a.kg; });
      return { month: k, kg: r2(m.kg), money: m.money, top: top.slice(0, 3) };
    }),
    days: Object.keys(days).sort().map(function (k) { const x = days[k]; x.kg = r2(x.kg); return x; }),
    customers: Object.keys(custs).map(function (k) { const x = custs[k]; x.kg = r2(x.kg); return x; }).sort(function (a, b) { return b.sales - a.sales; }).slice(0, 10)
  };
}

function debts_() {
  const map = {};
  const get = function (n) {
    if (!map[n]) map[n] = { name: n, opening: 0, bought: 0, paidNow: 0, collected: 0, balance: 0, last: '' };
    return map[n];
  };
  readCustomers_().forEach(function (c) { get(c.name).opening = c.opening; });
  orders_().forEach(function (o) {
    if (o.status !== OK || !o.customer) return;
    const c = get(o.customer);
    c.bought += o.total; c.paidNow += o.paid;
    if (o.date > c.last) c.last = o.date;
  });
  payments_().forEach(function (p) {
    if (p.status !== OK || !p.customer) return;
    get(p.customer).collected += p.amount;
  });
  const list = Object.keys(map).map(function (k) {
    const c = map[k];
    c.balance = c.opening + c.bought - c.paidNow - c.collected;
    return c;
  }).sort(function (a, b) { return b.balance - a.balance; });
  return { list: list, total: list.reduce(function (a, c) { return a + Math.max(0, c.balance); }, 0) };
}

function customer_(name) {
  name = String(name || '').trim();
  const info = readCustomers_().filter(function (c) { return c.name === name; })[0] ||
    { name: name, phone: '', address: '', opening: 0, note: '' };
  const items = orders_().filter(function (o) { return o.customer === name; })
    .concat(payments_().filter(function (p) { return p.customer === name; }))
    .sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : a.createdMs - b.createdMs; });
  let bal = info.opening;
  items.forEach(function (it) {
    if (it.status === OK) bal += it.kind === 'order' ? it.total - it.paid : -it.amount;
    it.balanceAfter = bal;
  });
  return { info: info, overrides: readOverrides_()[name] || {}, balance: bal, items: items.reverse() };
}

function file_(id) {
  const f = DriveApp.getFileById(String(id));
  if (!inRoot_(f)) throw new Error('Không được mở file này.');
  const b = f.getBlob();
  return { name: f.getName(), mime: b.getContentType(), base64: Utilities.base64Encode(b.getBytes()) };
}

/* ============================ DRIVE ============================ */

function rootFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('ROOT_FOLDER');
  if (id) {
    try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) { }
  }
  const f = DriveApp.createFolder('Sổ bán hàng - Ghi âm & Ảnh');
  props.setProperty('ROOT_FOLDER', f.getId());
  return f;
}

function childFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function dayFolder_(date) {
  const c = CacheService.getScriptCache();
  const id = c.get('folder:' + date);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { } }
  const f = childFolder_(childFolder_(rootFolder_(), date.slice(0, 7)), date);
  try { c.put('folder:' + date, f.getId(), 21600); } catch (e) { }
  return f;
}

function inRoot_(file) {
  const rootId = rootFolder_().getId();
  let level = [file];
  for (let depth = 0; depth < 4; depth++) {
    const next = [];
    for (let i = 0; i < level.length; i++) {
      const it = level[i].getParents();
      while (it.hasNext()) {
        const p = it.next();
        if (p.getId() === rootId) return true;
        next.push(p);
      }
    }
    level = next;
    if (!level.length) break;
  }
  return false;
}

/* ============================ TIỆN ÍCH ============================ */

function num_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  if (v === null || v === undefined || v === '') return 0;
  const s = String(v).trim().replace(/\s/g, '');
  // "1.250.000" → 1250000 ; "47,5" → 47.5
  const cleaned = /^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s) ? s.replace(/\./g, '').replace(',', '.') : s.replace(',', '.');
  const n = parseFloat(cleaned);
  return isFinite(n) ? n : 0;
}
function round2_(n) { return Math.round(n * 100) / 100; }
function norm_(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/g, 'd')
    .replace(/\s+/g, ' ').trim();
}
function splitList_(s) { return String(s || '').split(',').map(function (x) { return x.trim(); }).filter(String); }
function todayStr_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function nowStr_() { return Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'); }
function validDate_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || '')) ? String(s) : ''; }
function toDate_(s) { return Utilities.parseDate(s, TZ, 'yyyy-MM-dd'); }
function isDate_(v) { return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime()); }
function dateStr_(v) {
  if (isDate_(v)) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  const s = String(v || '').trim();
  let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  m = s.match(/^\d{4}-\d{2}-\d{2}/);
  return m ? m[0] : '';
}
function timeStr_(v) { return isDate_(v) ? Utilities.formatDate(v, TZ, 'HH:mm') : ''; }
function msOf_(v) { return isDate_(v) ? v.getTime() : 0; }
function parseFiles_(v) {
  try { const f = JSON.parse(v || '{}'); return { audio: f.audio || '', photos: f.photos || [] }; }
  catch (e) { return { audio: '', photos: [] }; }
}
function fmtNum_(n) {
  const r = round2_(n);
  const parts = String(r).split('.');
  return parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.') + (parts[1] ? ',' + parts[1] : '');
}
function fmtMoney_(n) { return fmtNum_(Math.round(n)) + 'đ'; }
function cleanMime_(m) { return String(m || '').split(';')[0].trim().toLowerCase(); }
function extOf_(mime) {
  return ({ 'audio/mp4': 'm4a', 'audio/x-m4a': 'm4a', 'audio/aac': 'aac', 'audio/webm': 'webm', 'audio/ogg': 'ogg',
            'audio/mpeg': 'mp3', 'audio/wav': 'wav', 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp',
            'image/heic': 'heic' })[mime] || 'bin';
}

/** Chẩn đoán tốc độ AI – chạy từ trình soạn code (chọn hàm chanDoanAI → Chạy), xem kết quả ở Nhật ký thực thi. */
function chanDoanAI() {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  const st = getSettings_();
  const tests = [[String(st['Mô hình AI'] || 'gemini-2.5-flash'), { thinkingConfig: { thinkingBudget: 0 } }],
                 [String(st['Mô hình AI dự phòng'] || 'gemini-flash-lite-latest'), {}],
                 ['gemini-flash-latest', {}]];
  tests.forEach(function (t) {
    const s = Date.now();
    const body = { contents: [{ role: 'user', parts: [{ text: 'Trả về JSON {"ok":true}' }] }], generationConfig: Object.assign({ responseMimeType: 'application/json' }, t[1]) };
    let code = 'x', msg = '';
    try {
      const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + t[0] + ':generateContent',
        { method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body) });
      code = r.getResponseCode(); msg = r.getContentText().slice(0, 160).replace(/\s+/g, ' ');
    } catch (e) { msg = e.message; }
    Logger.log(t[0] + ' ' + JSON.stringify(t[1]) + ' => ' + code + ' trong ' + (Date.now() - s) + 'ms ' + (code === 200 ? '' : msg));
  });
}


/* ======================= ĐÃ GỬI PHIẾU CHO KHÁCH ======================= */
/** { hd: { 'yyyy-MM-dd': { khách: 'HH:mm dd/MM · người' } }, no: { 'yyyy-MM': {...} } } */
function sent_() {
  const out = { hd: {}, no: {} };
  if (!sheet_(SHEET.GUI)) return out;
  rows_(SHEET.GUI).forEach(function (r) {
    const kind = /bảng/i.test(String(r[2])) ? 'no' : 'hd';
    const key = isDate_(r[3]) ? (kind === 'no' ? Utilities.formatDate(r[3], TZ, 'yyyy-MM') : dateStr_(r[3])) : String(r[3]).replace(/^'/, '').trim();
    const cus = String(r[4] || '').trim();
    if (!key || !cus) return;
    const t = isDate_(r[0]) ? Utilities.formatDate(r[0], TZ, 'HH:mm dd/MM') : String(r[0]);
    const m = out[kind][key] = out[kind][key] || {};
    m[cus] = { time: t, user: String(r[1] || ''), n: ((m[cus] && m[cus].n) || 0) + 1 };
  });
  return out;
}
function markSent_(p) {
  const kind = p.kind === 'no' ? 'no' : 'hd';
  const key = String(p.key || '').trim(), cus = String(p.customer || '').trim();
  if (!cus || !(kind === 'no' ? /^\d{4}-\d{2}$/ : /^\d{4}-\d{2}-\d{2}$/).test(key)) throw new Error('Thiếu thông tin phiếu đã gửi.');
  const sh = sheet_(SHEET.GUI) || ensureSheet_(ss_(), SHEET.GUI, HEADERS.DaGuiKhach);
  sh.getRange(sh.getLastRow() + 1, 1, 1, 5).setValues([[new Date(), String(p.user || ''), kind === 'no' ? 'Bảng tổng nợ' : 'Hóa đơn', "'" + key, cus]]);
  return { ok: true, time: Utilities.formatDate(new Date(), TZ, 'HH:mm dd/MM') };
}


/**
 * Một lần (12/2026): bỏ Giá sỉ 2 / Giá lẻ 2, chỉ giữ Giá sỉ + Giá lẻ.
 * Nhà đang dùng "… 2": chuyển về loại chính, giá nào khác thì ghi thành GIÁ RIÊNG của nhà đó (không mất giá).
 * Nhà chưa chọn loại giá → Giá lẻ.
 */
function migrateTwoLists_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('twoLists')) return;
  const lp = readListPrices_();
  const ov = readOverrides_();
  const kh = sheet_(SHEET.KH);
  const kd = rows_(SHEET.KH);
  const base = { 'Giá sỉ 2': 'Giá sỉ 1', 'Giá lẻ 2': 'Giá lẻ 1' };
  const target = { 'Giá sỉ 2': 'Giá sỉ', 'Giá lẻ 2': 'Giá lẻ', 'Giá sỉ 1': 'Giá sỉ', 'Giá lẻ 1': 'Giá lẻ', 'Giá sỉ': 'Giá sỉ', 'Giá lẻ': 'Giá lẻ' };
  kd.forEach(function (r, i) {
    const name = String(r[KH.TEN] || '').trim(); if (!name) return;
    const t = String(r[KH.LOAI] || '').trim();
    if (base[t] && lp.prices[t]) {
      const b = lp.prices[base[t]] || {}, mine = ov[name] || {}, add = {};
      Object.keys(lp.prices[t]).forEach(function (prod) {
        const pr = lp.prices[t][prod];
        if (pr > 0 && pr !== b[prod] && !mine[prod] && prod.indexOf(GROUP_MARK) !== 0) add[prod] = pr;
      });
      if (Object.keys(add).length) setOverrides_(name, add, 'Tự chuyển ' + t);
    }
    const nt = target[t] || DEFAULT_LIST;
    if (nt !== t) kh.getRange(i + 2, KH.LOAI + 1).setValue(nt);
  });
  props.setProperty('twoLists', '1');
  MEMO_ = {};
}

/* ================= HÓA ĐƠN TỔNG HỢP NGÀY → PDF lên Drive (tự chạy ~22h) ================= */
const DAILY_FOLDER_ID = '1h0HTo3lxDrcckgo19-pwxWlsgrUB4boK';   // SỔ BÁN HÀNG HỒNG VÂN / Hóa đơn hàng ngày

function dailyFolder_() {
  try { const f = DriveApp.getFolderById(DAILY_FOLDER_ID); if (!f.isTrashed()) return f; } catch (e) { }
  // dự phòng: tạo cạnh file Sheet
  const parent = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).getParents();
  return childFolder_(parent.hasNext() ? parent.next() : DriveApp.getRootFolder(), 'Hóa đơn hàng ngày');
}

/** Gom hàng bán trong ngày theo từng nhà (2 lần mua trong ngày → gộp), chun ghi từng bao. */
function daySummaryGroups_(date) {
  const prods = {}; readProducts_().forEach(function (p) { prods[p.name] = p; });
  const fmt = function (n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); };
  const fkg = function (n) { return String(round2_(n)).replace('.', ','); };
  const by = {};
  orders_().filter(function (o) { return o.date === date && o.status === OK; })
    .sort(function (a, b) { return (a.createdMs || 0) - (b.createdMs || 0); })
    .forEach(function (o) {
      const g = by[o.customer] = by[o.customer] || { name: o.customer, total: 0, lines: [], bagNo: {} };
      g.total += o.total;
      (o.lines || []).forEach(function (l) {
        const p = prods[l.product];
        const isChun = (p && !p.kgStd) || /^chun/i.test(l.product);
        if (isChun && l.bags && l.bags.length) {
          l.bags.forEach(function (kg) {
            const n = g.bagNo[l.product] = (g.bagNo[l.product] || 0) + 1;
            g.lines.push({ prod: l.product, name: l.product + ' – bao ' + n, qty: fkg(kg) + ' kg', price: fmt(l.price), amount: Math.round(kg * l.price) });
          });
          return;
        }
        const kg = l.kg || l.qty, key = l.product + '|' + l.price;
        const old = g.lines.filter(function (x) { return x.key === key; })[0];
        if (old) { old.kgN += kg; old.cnt += l.qty; old.amount += Math.round(kg * l.price); }
        else g.lines.push({ key: key, prod: l.product, product: l.product, unit: l.unit || (p && p.unit) || 'bịch', kgN: kg, cnt: l.qty, hasKg: !!l.kg, price: fmt(l.price), amount: Math.round(kg * l.price) });
      });
    });
  return Object.keys(by).map(function (k) { return by[k]; })
    .sort(function (a, b) { return a.name.localeCompare(b.name, 'vi'); })
    .map(function (g) {
      const ord = {}; g.lines.forEach(function (x, i) { if (!(x.prod in ord)) ord[x.prod] = i; });
      g.lines = g.lines.map(function (x, i) { return [x, i]; })
        .sort(function (a, b) { return ord[a[0].prod] - ord[b[0].prod] || a[1] - b[1]; })
        .map(function (a) {
          const x = a[0];
          return x.key ? { name: x.product + (x.cnt && x.kgN !== x.cnt ? ' (' + fkg(x.cnt) + ' ' + x.unit + ')' : ''),
                           qty: fkg(x.kgN) + (x.hasKg ? ' kg' : ''), price: x.price, amount: x.amount } : x;
        });
      g.fmt = fmt;
      return g;
    });
}

function daySummaryHtml_(date, groups) {
  const fmt = function (n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); };
  const esc = function (s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;'); };
  const d = date.split('-'), dmy = d[2] + '/' + d[1] + '/' + d[0];
  const total = groups.reduce(function (a, g) { return a + g.total; }, 0);
  let rows = '';
  groups.forEach(function (g, i) {
    rows += '<tr class="h"><td class="c">' + (i + 1) + '</td><td colspan="3"><b>' + esc(g.name) + '</b></td><td class="r"><b>' + fmt(g.total) + '</b></td></tr>';
    g.lines.forEach(function (l) {
      rows += '<tr><td></td><td class="n">' + esc(l.name) + '</td><td class="r">' + esc(l.qty) + '</td><td class="r">' + esc(l.price) + '</td><td class="r">' + fmt(l.amount) + '</td></tr>';
    });
  });
  return '<html><head><meta charset="utf-8"><style>' +
    '@page{size:A4;margin:12mm 10mm}body{font-family:Arial,Helvetica,sans-serif;color:#14286b;margin:0}' +
    'h1{font-family:"Times New Roman",serif;color:#cf1d24;text-align:center;font-size:24pt;margin:0 0 2mm}' +
    '.sub{text-align:center;color:#cf1d24;font-style:italic;font-size:11pt;margin-bottom:4mm}' +
    'table{width:100%;border-collapse:collapse;font-size:12pt}th,td{border:1.3px solid #cf1d24;padding:5px 8px}' +
    'th{background:#fbe4e5;color:#cf1d24;font-size:11.5pt}thead{display:table-header-group}tr{page-break-inside:avoid}' +
    '.h td{background:#fff6e5;color:#000;font-size:13pt}.c{text-align:center}.r{text-align:right;white-space:nowrap}.n{padding-left:16px}' +
    '.t td{background:#fbe4e5;color:#cf1d24;font-weight:bold;font-size:14pt}' +
    '</style></head><body><h1>HÓA ĐƠN TỔNG HỢP NGÀY ' + dmy + '</h1><div class="sub">' + groups.length + ' nhà</div>' +
    '<table><thead><tr><th style="width:7%">STT</th><th>TÊN SẢN PHẨM</th><th style="width:15%">SỐ LƯỢNG</th><th style="width:14%">ĐƠN GIÁ</th><th style="width:19%">THÀNH TIỀN</th></tr></thead><tbody>' +
    rows + '<tr class="t"><td colspan="4" class="c">TỔNG CỘNG</td><td class="r" style="color:#14286b">' + fmt(total) + '</td></tr></tbody></table></body></html>';
}

/** Xuất PDF tổng hợp ngày vào Drive (ghi đè bản cũ cùng ngày). date bỏ trống = hôm nay. */
function xuatTongHopNgay(date) {
  date = validDate_(typeof date === 'string' ? date : '') || todayStr_();
  MEMO_ = {};
  const groups = daySummaryGroups_(date);
  if (!groups.length) { console.log('Ngày ' + date + ' chưa bán hàng – không xuất.'); return null; }
  const d = date.split('-');
  const name = 'Hóa đơn tổng hợp ' + d[2] + '-' + d[1] + '-' + d[0] + '.pdf';
  const folder = childFolder_(dailyFolder_(), 'Tháng ' + d[1] + '-' + d[0]);
  const old = folder.getFilesByName(name);
  while (old.hasNext()) old.next().setTrashed(true);
  const pdf = Utilities.newBlob(daySummaryHtml_(date, groups), 'text/html', 'x.html').getAs('application/pdf').setName(name);
  const f = folder.createFile(pdf);
  console.log('Đã lưu ' + name + ' (' + groups.length + ' nhà)');
  return f.getUrl();
}

/**
 * Hẹn giờ chạy mỗi 30 phút: chỉ xuất khi đã 23h30–23h59 và hôm nay chưa xuất.
 * (Google không cho đặt đúng phút, nên kiểm tra giờ ở đây.)
 */
function tuDongXuatTongHop() {
  const P = PropertiesService.getScriptProperties();
  // cập nhật file tháng khi có phiếu mới / sửa / thu nợ (hoặc 30 phút một lần cho chắc)
  const last = Number(P.getProperty('syncAt') || 0);
  if (P.getProperty('syncDirty') || Date.now() - last > 30 * 60000) {
    try { syncMonths_(false); P.setProperty('syncAt', String(Date.now())); } catch (e) { console.log('syncMonths lỗi: ' + e); }
  }
  const now = new Date();
  const hm = Number(Utilities.formatDate(now, TZ, 'H')) * 60 + Number(Utilities.formatDate(now, TZ, 'm'));
  if (hm < 23 * 60 + 30) return;
  const today = todayStr_(), props = PropertiesService.getScriptProperties();
  if (props.getProperty('dailyDone') === today) return;
  xuatTongHopNgay(today);
  props.setProperty('dailyDone', today);
}

/* ======================= FILE ĐƠN HÀNG THEO THÁNG =======================
 * Mỗi tháng 1 file "Đơn hàng MM-YYYY" (thư mục "Đơn hàng theo tháng"):
 *   - tab "Tổng hợp tháng": tổng theo từng nhà + ô chọn nhà để xem chi tiết cả tháng
 *   - tab "Tất cả đơn": mọi dòng trong tháng, có bộ lọc
 *   - mỗi ngày 1 tab "dd-MM"
 * Sổ chính vẫn là gốc để tính nợ; file tháng được chép ra (tự cập nhật 15 phút/lần).
 */
const MONTH_FOLDER_NAME = 'Đơn hàng theo tháng';
const MF_SUM = 'Tổng hợp tháng', MF_ALL = 'Tất cả đơn';

function mainParentFolder_() {
  const it = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).getParents();
  return it.hasNext() ? it.next() : DriveApp.getRootFolder();
}

function monthFile_(ym) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('mf:' + ym);
  if (id) { try { const f = DriveApp.getFileById(id); if (!f.isTrashed()) return { ss: SpreadsheetApp.openById(id), isNew: false }; } catch (e) { } }
  const folder = childFolder_(mainParentFolder_(), MONTH_FOLDER_NAME);
  const name = 'Đơn hàng ' + ym.slice(5) + '-' + ym.slice(0, 4);
  const it = folder.getFilesByName(name);
  let ss, isNew = false;
  if (it.hasNext()) ss = SpreadsheetApp.openById(it.next().getId());
  else {
    ss = SpreadsheetApp.create(name);
    DriveApp.getFileById(ss.getId()).moveTo(folder);
    const main = SpreadsheetApp.getActiveSpreadsheet();
    try { ss.setSpreadsheetLocale(main.getSpreadsheetLocale()); } catch (e) { }
    ss.setSpreadsheetTimeZone(TZ);
    isNew = true;
  }
  props.setProperty('mf:' + ym, ss.getId());
  props.deleteProperty('mh:' + ym);       // file mới/tìm lại → ghi lại toàn bộ
  return { ss: ss, isNew: isNew };
}

/** Dữ liệu của mọi tháng: {ym: {days: {date: {orders, pays}}}} (bỏ phiếu đã hủy) */
function monthsData_() {
  const out = {};
  const put = function (x, k) {
    const ym = x.date.slice(0, 7); if (!ym) return;
    const m = out[ym] = out[ym] || { days: {} };
    const d = m.days[x.date] = m.days[x.date] || { orders: [], pays: [] };
    d[k].push(x);
  };
  orders_().forEach(function (o) { if (o.status === OK && o.date) put(o, 'orders'); });
  payments_().forEach(function (p) { if (p.status === OK && p.date) put(p, 'pays'); });
  Object.keys(out).forEach(function (ym) {
    Object.keys(out[ym].days).forEach(function (d) {
      const x = out[ym].days[d];
      x.orders.sort(function (a, b) { return (a.createdMs || 0) - (b.createdMs || 0); });
      x.pays.sort(function (a, b) { return (a.createdMs || 0) - (b.createdMs || 0); });
    });
  });
  return out;
}

function lineRows_(o, withDate) {
  const rows = [];
  (o.lines.length ? o.lines : [{ product: o.detail || '', qty: '', unit: '', kg: o.kg, price: '', bags: [] }]).forEach(function (l) {
    const amount = l.price !== '' ? Math.round((l.kg || l.qty) * l.price) : o.total;
    const r = [o.created, o.id, o.customer, l.product, l.bags.length || l.qty, l.bags.length ? 'bao' : l.unit, l.kg || '',
      l.bags.length ? l.bags.join(' + ') : '', l.price, amount, '', o.user, o.note];
    rows.push(withDate ? [dmy_(o.date)].concat(r) : r);
  });
  if (rows.length && o.paid) rows[0][withDate ? 11 : 10] = o.paid;
  return rows;
}
function dmy_(d) { return d.slice(8, 10) + '/' + d.slice(5, 7) + '/' + d.slice(0, 4); }
function hash_(v) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(v), Utilities.Charset.UTF_8));
}

const DAY_HEAD = ['Giờ', 'Mã phiếu', 'Khách', 'Mặt hàng', 'Số lượng', 'ĐV', 'Kg', 'Kg từng bao', 'Đơn giá', 'Thành tiền', 'Trả ngay', 'Người ghi', 'Ghi chú'];

function writeDaySheet_(ss, date, d) {
  const name = date.slice(8, 10) + '-' + date.slice(5, 7);
  let sh = ss.getSheetByName(name);
  if (!sh) {
    const days = ss.getSheets().map(function (s) { return s.getName(); }).filter(function (n) { return /^\d\d-\d\d$/.test(n) && n < name; });
    sh = ss.insertSheet(name, 2 + days.length);
  }
  sh.clear();
  const rows = [];
  d.orders.forEach(function (o) { lineRows_(o, false).forEach(function (r) { rows.push(r); }); });
  const sales = d.orders.reduce(function (a, o) { return a + o.total; }, 0);
  const paidNow = d.orders.reduce(function (a, o) { return a + o.paid; }, 0);
  const coll = d.pays.reduce(function (a, p) { return a + p.amount; }, 0);
  const nC = Object.keys(d.orders.reduce(function (m, o) { m[o.customer] = 1; return m; }, {})).length;
  sh.getRange(1, 1).setValue('NGÀY ' + dmy_(date) + '  ·  ' + d.orders.length + ' phiếu bán (' + nC + ' nhà)  ·  Tiền hàng: ' + fmtVnd_(sales) +
    '  ·  Trả ngay: ' + fmtVnd_(paidNow) + '  ·  Thu nợ: ' + fmtVnd_(coll)).setFontWeight('bold').setFontSize(12).setFontColor('#cf1d24');
  let r = 3;
  sh.getRange(r, 1, 1, DAY_HEAD.length).setValues([DAY_HEAD]).setFontWeight('bold').setBackground('#fbe4e5').setFontColor('#cf1d24');
  if (rows.length) {
    sh.getRange(r + 1, 1, rows.length, DAY_HEAD.length).setValues(rows);
    sh.getRange(r + 1, 9, rows.length, 3).setNumberFormat('#,##0');
    // tô nhạt xen kẽ theo phiếu cho dễ nhìn
    let row = r + 1, alt = false;
    d.orders.forEach(function (o) { const n = Math.max(1, o.lines.length); if (alt) sh.getRange(row, 1, n, DAY_HEAD.length).setBackground('#fff6e5'); alt = !alt; row += n; });
    r += rows.length + 1;
    sh.getRange(r, 9, 1, 3).setValues([['TỔNG', sales, paidNow || '']]).setFontWeight('bold');
    sh.getRange(r, 10, 1, 2).setNumberFormat('#,##0');
  } else { r += 1; sh.getRange(r, 1).setValue('(Không bán hàng)'); }
  if (d.pays.length) {
    r += 2;
    sh.getRange(r, 1).setValue('THU NỢ').setFontWeight('bold').setFontColor('#0b6b2f');
    sh.getRange(r + 1, 1, 1, 6).setValues([['Giờ', 'Mã phiếu', 'Khách', 'Số tiền', 'Người ghi', 'Ghi chú']]).setFontWeight('bold').setBackground('#e6f4ea');
    const pr = d.pays.map(function (p) { return [p.created, p.id, p.customer, p.amount, p.user, p.note]; });
    sh.getRange(r + 2, 1, pr.length, 6).setValues(pr);
    sh.getRange(r + 2, 4, pr.length, 1).setNumberFormat('#,##0');
  }
  sh.getRange('A4:A').setNumberFormat('HH:mm');
  sh.setFrozenRows(3);
  [55, 150, 150, 130, 70, 45, 60, 120, 80, 100, 90, 80, 160].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
}
function fmtVnd_(n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.') + 'đ'; }

function writeMonthSummary_(ss, ym, m, bal) {
  const main = SpreadsheetApp.getActiveSpreadsheet();
  const dates = Object.keys(m.days).sort();
  // Tất cả đơn
  let all = ss.getSheetByName(MF_ALL) || ss.insertSheet(MF_ALL, 1);
  const head = ['Ngày'].concat(DAY_HEAD);
  const rows = [];
  dates.forEach(function (d) { m.days[d].orders.forEach(function (o) { lineRows_(o, true).forEach(function (r) { rows.push(r); }); }); });
  dates.forEach(function (d) { m.days[d].pays.forEach(function (p) { rows.push([dmy_(d), p.created, p.id, p.customer, 'Thu nợ', '', '', '', '', '', -p.amount, '', p.user, p.note]); }); });
  if (all.getFilter()) all.getFilter().remove();
  all.clear();
  all.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#fbe4e5').setFontColor('#cf1d24');
  if (rows.length) {
    all.getRange(2, 1, rows.length, head.length).setValues(rows);
    all.getRange(2, 10, rows.length, 3).setNumberFormat('#,##0');
  }
  all.getRange('A2:A').setNumberFormat('dd/MM/yyyy');
  all.getRange('B2:B').setNumberFormat('HH:mm');
  all.getRange(1, 1, Math.max(2, rows.length + 1), head.length).createFilter();
  all.setFrozenRows(1);
  [80, 55, 150, 150, 130, 70, 45, 60, 120, 80, 100, 90, 80, 160].forEach(function (w, i) { all.setColumnWidth(i + 1, w); });

  // Tổng hợp tháng
  let sum = ss.getSheetByName(MF_SUM);
  let keep = '';
  if (sum) keep = String(sum.getRange('C3').getValue() || ''); else sum = ss.insertSheet(MF_SUM, 0);
  sum.clear();
  const by = {};
  dates.forEach(function (d) {
    m.days[d].orders.forEach(function (o) {
      const c = by[o.customer] = by[o.customer] || { n: 0, kg: 0, sales: 0, paid: 0, coll: 0, days: {} };
      c.n++; c.kg += o.kg; c.sales += o.total; c.paid += o.paid; c.days[d] = 1;
    });
    m.days[d].pays.forEach(function (p) { const c = by[p.customer] = by[p.customer] || { n: 0, kg: 0, sales: 0, paid: 0, coll: 0, days: {} }; c.coll += p.amount; });
  });
  const names = Object.keys(by).sort(function (a, b) { return a.localeCompare(b, 'vi'); });
  sum.getRange(1, 1).setValue('TỔNG HỢP THÁNG ' + ym.slice(5) + '/' + ym.slice(0, 4)).setFontWeight('bold').setFontSize(15).setFontColor('#cf1d24');
  sum.getRange(3, 1, 1, 2).setValues([['Chọn nhà để xem chi tiết cả tháng ➜', '']]).setFontWeight('bold');
  const cell = sum.getRange('C3');
  if (names.length) cell.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(names, true).build());
  cell.setValue(names.indexOf(keep) >= 0 ? keep : '').setBackground('#fff2cc').setFontWeight('bold').setFontSize(12);
  const t = ['Nhà', 'Số phiếu', 'Số ngày mua', 'Tổng kg', 'Tiền hàng', 'Trả ngay', 'Thu nợ trong tháng', 'CÒN NỢ (đến nay)'];
  sum.getRange(5, 1, 1, t.length).setValues([t]).setFontWeight('bold').setBackground('#fbe4e5').setFontColor('#cf1d24');
  const tr = names.map(function (n) { const c = by[n]; return [n, c.n, Object.keys(c.days).length, round2_(c.kg), c.sales, c.paid, c.coll, (bal && bal[n]) || 0]; });
  const tot = tr.reduce(function (a, r) { return [a[0], a[1] + r[1], '', round2_(a[3] + r[3]), a[4] + r[4], a[5] + r[5], a[6] + r[6], a[7] + r[7]]; }, ['TỔNG CỘNG', 0, '', 0, 0, 0, 0, 0]);
  if (tr.length) sum.getRange(6, 1, tr.length, t.length).setValues(tr);
  sum.getRange(6 + tr.length, 1, 1, t.length).setValues([tot]).setFontWeight('bold').setBackground('#fbe4e5');
  sum.getRange(6, 5, tr.length + 1, 4).setNumberFormat('#,##0');
  sum.getRange(5, 8, tr.length + 2, 1).setFontWeight('bold').setFontColor('#c5221f');
  // Chi tiết nhà đã chọn (cột I trở đi)
  sum.getRange('J3').setFormula(fx_(main, '=IF(C3="","",C3&"  ·  Tiền hàng: "&TEXT(SUMIFS(\'' + MF_ALL + '\'!K:K,\'' + MF_ALL + '\'!D:D,C3,\'' + MF_ALL + '\'!E:E,"<>Thu nợ"),"#,##0")&"  ·  Đã trả (trả ngay + thu nợ): "&TEXT(SUMIFS(\'' + MF_ALL + '\'!L:L,\'' + MF_ALL + '\'!D:D,C3)-SUMIFS(\'' + MF_ALL + '\'!L:L,\'' + MF_ALL + '\'!D:D,C3,\'' + MF_ALL + '\'!E:E,"Thu nợ")-SUMIFS(\'' + MF_ALL + '\'!K:K,\'' + MF_ALL + '\'!D:D,C3,\'' + MF_ALL + '\'!E:E,"Thu nợ"),"#,##0"))'))
    .setFontWeight('bold').setFontColor('#cf1d24');
  sum.getRange(5, 10, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#fbe4e5').setFontColor('#cf1d24');
  sum.getRange('J6').setFormula(fx_(main, '=IF(C3="","← Chọn nhà ở ô C3",IFERROR(FILTER(\'' + MF_ALL + '\'!A2:N,\'' + MF_ALL + '\'!D2:D=C3),"Nhà này không có đơn trong tháng"))'));
  sum.getRange('S6:U').setNumberFormat('#,##0');
  sum.getRange('J6:J').setNumberFormat('dd/MM/yyyy');
  sum.getRange('K6:K').setNumberFormat('HH:mm');
  sum.setFrozenRows(5);
  sum.setColumnWidth(1, 160); sum.setColumnWidth(3, 160);
  [5, 6, 7, 8].forEach(function (c) { sum.setColumnWidth(c, 115); });
  sum.setColumnWidth(9, 30);
  try { ss.setActiveSheet(sum); ss.moveActiveSheet(1); } catch (e) { }
  // bỏ tab trống mặc định
  ss.getSheets().forEach(function (s) { const n = s.getName(); if (n !== MF_SUM && n !== MF_ALL && !/^\d\d-\d\d$/.test(n) && s.getLastRow() === 0) ss.deleteSheet(s); });
}

/** Chép đơn hàng sang các file tháng. Chỉ ghi lại ngày nào có thay đổi. force = ghi lại hết. */
function syncMonths_(force) {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('syncDirty');
  MEMO_ = {};
  const data = monthsData_();
  const bal = {}; debts_().list.forEach(function (c) { bal[c.name] = c.balance; });
  const done = [];
  Object.keys(data).sort().forEach(function (ym) {
    const m = data[ym];
    const old = force ? {} : JSON.parse(props.getProperty('mh:' + ym) || '{}');
    const now = {};
    Object.keys(m.days).forEach(function (d) { now[d] = hash_(m.days[d]); });
    const custs = {}; Object.keys(m.days).forEach(function (d) { m.days[d].orders.concat(m.days[d].pays).forEach(function (x) { custs[x.customer] = bal[x.customer] || 0; }); });
    const bh = hash_(custs);
    const changed = Object.keys(now).filter(function (d) { return now[d] !== old[d]; });
    const removed = Object.keys(old).filter(function (d) { return d.charAt(0) !== '_' && !now[d]; });
    if (!changed.length && !removed.length && old._ && old._b === bh) return;
    const mf = monthFile_(ym);
    const ss = mf.ss;
    const redo = (mf.isNew || !JSON.parse(props.getProperty('mh:' + ym) || '{}')._) ? Object.keys(now) : changed;
    redo.forEach(function (d) { writeDaySheet_(ss, d, m.days[d]); });
    removed.forEach(function (d) { const s = ss.getSheetByName(d.slice(8, 10) + '-' + d.slice(5, 7)); if (s) ss.deleteSheet(s); });
    writeMonthSummary_(ss, ym, m, bal);
    now._ = 1; now._b = bh;
    props.setProperty('mh:' + ym, JSON.stringify(now));
    done.push(ym);
  });
  return done;
}

/** Menu: ghi lại toàn bộ file đơn hàng tháng. */
function capNhatFileDonHangThang() {
  anDuLieuGoc_();
  const done = syncMonths_(true);
  try { SpreadsheetApp.getUi().alert('Đã cập nhật file đơn hàng: ' + (done.join(', ') || 'không có gì')); } catch (e) { console.log(done); }
}

/** Ẩn các tab dữ liệu gốc trong sổ chính (vẫn dùng để tính nợ). */
function anDuLieuGoc_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  [SHEET.DH, SHEET.CT, SHEET.TN].forEach(function (n) { const s = ss.getSheetByName(n); if (s && !s.isSheetHidden()) s.hideSheet(); });
}
