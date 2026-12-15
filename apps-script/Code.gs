/**
 * SỔ ĐĂNG KÝ BIÊN BẢN SUG
 * Nhận phiếu từ ứng dụng "Ảnh hiện trường ra biên bản", cấp số tự động,
 * lưu PDF vào Google Drive theo năm / loại phiếu và ghi vào sổ.
 *
 * Cài đặt: dán toàn bộ tệp này vào Tiện ích mở rộng > Apps Script của Google Sheet,
 * chạy hàm setup() một lần, rồi Triển khai > Ứng dụng web
 * (Thực thi với tư cách: Tôi; Ai có quyền truy cập: Bất kỳ ai).
 */

// Mã bảng tính sổ đăng ký (phần giữa /d/ và /edit trong địa chỉ Sheet).
// Để trống nếu mã Apps Script được mở từ menu Tiện ích mở rộng của chính Sheet đó.
const SHEET_ID = '';
function ss() { return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive(); }

const TAB_PHIEU = 'Phiếu';
const TAB_NV = 'Nhân viên';
const TAB_CH = 'Cấu hình';
const TAB_DM = 'Danh mục';
const TEN_THU_MUC_GOC = 'HỒ SƠ BIÊN BẢN SUG';
const TRANG_THAI = ['Đang tạo', 'Đã lập', 'Đã gửi', 'Đã ký duyệt', 'Hoàn thành', 'Hủy'];

// Cột của trang "Phiếu" (thứ tự không được đổi)
const COT = ['Thời gian gửi', 'Số phiếu', 'Loại phiếu', 'Ngày lập', 'Công trình / tòa', 'Hạng mục', 'Vị trí',
  'Người lập', 'Email người lập', 'Mã hồ sơ', 'Trạng thái', 'Tệp PDF', 'Mã nội bộ', 'Ghi chú'];
const C = { gui: 1, so: 2, loai: 3, ngay: 4, ct: 5, hm: 6, vt: 7, ten: 8, email: 9, mahs: 10, tt: 11, pdf: 12, id: 13, gc: 14 };

// Loại phiếu: [số thứ tự thư mục, tên, ký hiệu]
const LOAI = {
  kiemtra:   ['01', 'Biên bản kiểm tra', 'BB-KT'],
  khoiluong: ['02', 'Phiếu kiểm tra và xác định khối lượng bảo trì', 'PKT-KL'],
  tomtat:    ['03', 'Báo cáo đề xuất Chủ đầu tư', 'BC'],
  kehoach:   ['04', 'Kế hoạch, dự toán bảo trì', 'KH-BT'],
  nhatky:    ['05', 'Nhật ký bảo trì', 'NK'],
  nghiemthu: ['06', 'Biên bản nghiệm thu', 'BB-NT'],
  yeucaubh:  ['07', 'Phiếu yêu cầu sửa chữa bảo hành', 'YCBH'],
  kiemtrabh: ['08', 'Phiếu kiểm tra sau bảo hành', 'KTBH'],
  mucluc:    ['09', 'Danh mục hồ sơ bảo trì', 'DMHS']
};

/* ---------- Cài đặt lần đầu ---------- */
function setup() {
  const book = ss();
  const me = Session.getEffectiveUser().getEmail();

  let sh = book.getSheetByName(TAB_PHIEU) || book.insertSheet(TAB_PHIEU, 0);
  if (sh.getLastRow() === 0) {
    sh.appendRow(COT);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, COT.length).setFontWeight('bold').setBackground('#D9E2F3').setWrap(true);
    sh.setColumnWidths(1, COT.length, 130);
    sh.setColumnWidth(C.hm, 220); sh.setColumnWidth(C.vt, 220); sh.setColumnWidth(C.pdf, 110);
    sh.hideColumns(C.id);
  }
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(TRANG_THAI, true).build();
  sh.getRange(2, C.tt, 2000, 1).setDataValidation(rule);

  let nv = book.getSheetByName(TAB_NV) || book.insertSheet(TAB_NV);
  if (nv.getLastRow() === 0) {
    nv.appendRow(['Email', 'Họ tên', 'Chức vụ', 'Quyền', 'Hoạt động']);
    nv.appendRow([me, 'Trưởng Ban quản lý tòa nhà', 'Trưởng Ban quản lý tòa nhà', 'Quản lý', 'Có']);
    nv.setFrozenRows(1);
    nv.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#D9E2F3');
    nv.getRange(2, 4, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Nhân viên', 'Quản lý'], true).build());
    nv.getRange(2, 5, 500, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Có', 'Không'], true).build());
    nv.setColumnWidth(1, 240); nv.setColumnWidth(2, 200);
  }

  let dm = book.getSheetByName(TAB_DM) || book.insertSheet(TAB_DM);
  if (dm.getLastRow() === 0) {
    dm.appendRow(['Tòa / công trình', 'Hạng mục', 'Nhà thầu']);
    dm.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#D9E2F3');
  }

  let ch = book.getSheetByName(TAB_CH) || book.insertSheet(TAB_CH);
  if (ch.getLastRow() === 0) {
    ch.appendRow(['Khóa', 'Giá trị', 'Giải thích']);
    ch.appendRow(['CLIENT_ID', '', 'Mã đăng nhập Google (OAuth Client ID) lấy ở Google Cloud']);
    ch.appendRow(['THU_MUC_GOC_ID', '', 'Tự điền khi chạy setup()']);
    ch.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#D9E2F3');
    ch.setColumnWidth(2, 420); ch.setColumnWidth(3, 380);
  }
  if (!cfg('THU_MUC_GOC_ID')) {
    const it = DriveApp.getFoldersByName(TEN_THU_MUC_GOC);
    const root = it.hasNext() ? it.next() : DriveApp.createFolder(TEN_THU_MUC_GOC);
    setCfg('THU_MUC_GOC_ID', root.getId());
  }
  setupBaoHanh();
  try { ss().toast('Đã cài đặt xong sổ đăng ký và thư mục ' + TEN_THU_MUC_GOC); } catch (e) {}
}

function cfg(k) {
  const sh = ss().getSheetByName(TAB_CH);
  if (!sh) return '';
  const v = sh.getDataRange().getValues();
  for (const r of v) if (r[0] === k) return String(r[1] || '').trim();
  return '';
}
function setCfg(k, val) {
  const sh = ss().getSheetByName(TAB_CH);
  const v = sh.getDataRange().getValues();
  for (let i = 0; i < v.length; i++) if (v[i][0] === k) { sh.getRange(i + 1, 2).setValue(val); return; }
  sh.appendRow([k, val, '']);
}

/* ---------- Nhận yêu cầu từ ứng dụng ---------- */
function doGet() {
  return out({ ok: true, ten: 'Sổ đăng ký biên bản SUG' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (x) { return out({ ok: false, loi: 'Dữ liệu gửi lên không đọc được.' }); }
  const u = xacThuc(req.token);
  if (!u.ok) return out(u);
  try {
    if (req.action === 'hello') {
      const dm = danhMuc(); let dem = null;
      try { const d = dsViec(); dem = d.dem; dm.nhathau = [...new Set(d.nhathau.map(n => n.ten).concat(dm.nhathau))]; } catch (e) {}
      return out({ ok: true, ten: u.ten, email: u.email, quyen: u.quyen, danhmuc: dm, dem: dem });
    }
    if (req.action === 'viec') return out(dsViec());
    if (req.action === 'capnhat') return out(capNhatViec(req, u));
    if (req.action === 'chitiet') return out(chiTietViec(req));
    if (req.action === 'reserve') return out(capSo(req, u));
    if (req.action === 'save') return out(luuPhieu(req, u));
    return out({ ok: false, loi: 'Yêu cầu không hợp lệ.' });
  } catch (x) {
    return out({ ok: false, loi: 'Lỗi trên Google: ' + x.message });
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* Kiểm tra đăng nhập Google và danh sách nhân viên */
function xacThuc(token) {
  if (!token) return { ok: false, loi: 'Chưa đăng nhập Google.', dangNhap: true };
  const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return { ok: false, loi: 'Phiên đăng nhập đã hết hạn, hãy đăng nhập lại.', dangNhap: true };
  const t = JSON.parse(r.getContentText());
  const cid = cfg('CLIENT_ID');
  if (!cid || t.aud !== cid) return { ok: false, loi: 'Mã đăng nhập Google trong trang Cấu hình chưa đúng.' };
  if (String(t.email_verified) !== 'true') return { ok: false, loi: 'Email Google chưa được xác minh.' };
  const email = String(t.email || '').toLowerCase();
  const nv = timNhanVien(email);
  if (!nv) return { ok: false, loi: 'Tài khoản ' + email + ' chưa được Trưởng Ban quản lý cấp quyền gửi phiếu.', chuaCapQuyen: true };
  return { ok: true, email: email, ten: nv.ten || t.name || email, quyen: nv.quyen };
}

function timNhanVien(email) {
  const sh = ss().getSheetByName(TAB_NV);
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]).trim().toLowerCase() === email && String(v[i][4]).trim() !== 'Không') {
      return { ten: String(v[i][1] || '').trim(), quyen: String(v[i][3] || 'Nhân viên').trim() };
    }
  }
  return null;
}

function danhMuc() {
  const sh = ss().getSheetByName(TAB_DM);
  if (!sh || sh.getLastRow() < 2) return { toa: [], hangmuc: [], nhathau: [] };
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  const col = i => [...new Set(v.map(r => String(r[i] || '').trim()).filter(Boolean))];
  return { toa: col(0), hangmuc: col(1), nhathau: col(2) };
}

/* Cấp số phiếu kế tiếp theo loại và năm, ví dụ 015/BB-KT/2026 */
function capSo(req, u) {
  const L = LOAI[req.loai];
  if (!L) return { ok: false, loi: 'Loại phiếu không hợp lệ.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ss().getSheetByName(TAB_PHIEU);
    const nam = String(req.ngay || '').slice(0, 4) || String(new Date().getFullYear());
    const duoi = '/' + L[2] + '/' + nam;
    let max = 0;
    if (sh.getLastRow() > 1) {
      const so = sh.getRange(2, C.so, sh.getLastRow() - 1, 1).getValues();
      for (const r of so) {
        const s = String(r[0]);
        if (s.endsWith(duoi)) { const n = parseInt(s, 10); if (n > max) max = n; }
      }
    }
    const soPhieu = String(max + 1).padStart(3, '0') + duoi;
    const id = Utilities.getUuid();
    sh.appendRow([new Date(), soPhieu, L[1], req.ngay || '', req.congtrinh || '', req.hangmuc || '', req.vitri || '',
      u.ten, u.email, '', 'Đang tạo', '', id, '']);
    return { ok: true, so: soPhieu, id: id };
  } finally {
    lock.releaseLock();
  }
}

/* Lưu tệp PDF vào Drive: HỒ SƠ BIÊN BẢN SUG / năm / số loại phiếu */
function luuPhieu(req, u) {
  const L = LOAI[req.loai];
  if (!L) return { ok: false, loi: 'Loại phiếu không hợp lệ.' };
  if (!req.pdf) return { ok: false, loi: 'Không có tệp PDF.' };
  const sh = ss().getSheetByName(TAB_PHIEU);
  const row = timDong(sh, req.id);
  if (!row) return { ok: false, loi: 'Không tìm thấy số phiếu đã cấp, hãy gửi lại.' };
  const v = sh.getRange(row, 1, 1, COT.length).getValues()[0];
  if (String(v[C.email - 1]).toLowerCase() !== u.email && u.quyen !== 'Quản lý') return { ok: false, loi: 'Phiếu này do người khác lập.' };

  const root = DriveApp.getFolderById(cfg('THU_MUC_GOC_ID'));
  const nam = String(v[C.so - 1]).split('/').pop();
  const fNam = thuMucCon(root, nam);
  const fLoai = thuMucCon(fNam, L[0] + ' ' + L[1]);

  const ten = [req.ngay, req.congtrinh, String(v[C.so - 1]).replace(/\//g, '-'), req.hangmuc]
    .filter(Boolean).join(' ').replace(/[\\/:*?"<>|#%]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 150) + '.pdf';
  const blob = Utilities.newBlob(Utilities.base64Decode(req.pdf), 'application/pdf', ten);
  const file = fLoai.createFile(blob);

  sh.getRange(row, C.tt).setValue('Đã lập');
  sh.getRange(row, C.pdf).setRichTextValue(SpreadsheetApp.newRichTextValue().setText('Mở PDF').setLinkUrl(file.getUrl()).build());
  if (req.ghichu) sh.getRange(row, C.gc).setValue(req.ghichu);
  let bh = null;
  if (req.loai === 'yeucaubh' || req.loai === 'kiemtrabh') {
    if (!ss().getSheetByName(TAB_BH)) setupBaoHanh();
    bh = req.loai === 'yeucaubh' ? ghiLoiBaoHanh(String(v[C.so - 1]), req, u) : dongLoiBaoHanh(String(v[C.so - 1]), req, u);
  }
  return { ok: true, so: v[C.so - 1], url: file.getUrl(), thuMuc: nam + ' / ' + L[0] + ' ' + L[1], baohanh: bh };
}

function timDong(sh, id) {
  if (!id || sh.getLastRow() < 2) return 0;
  const ids = sh.getRange(2, C.id, sh.getLastRow() - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (ids[i][0] === id) return i + 2;
  return 0;
}

function thuMucCon(cha, ten) {
  const it = cha.getFoldersByName(ten);
  return it.hasNext() ? it.next() : cha.createFolder(ten);
}

/* ---------- Dùng sau: gom theo mã hồ sơ công việc ----------
 * Điền cột "Mã hồ sơ" trong trang Phiếu, rồi chạy hàm này.
 * Mỗi mã hồ sơ có một thư mục trong "THEO HỒ SƠ CÔNG VIỆC", chứa lối tắt tới các PDF.
 * Tệp gốc vẫn nằm nguyên chỗ cũ, nên xem được theo cả loại phiếu lẫn theo công việc.
 */
function gomTheoMaHoSo() {
  const sh = ss().getSheetByName(TAB_PHIEU);
  if (sh.getLastRow() < 2) return;
  const root = DriveApp.getFolderById(cfg('THU_MUC_GOC_ID'));
  const fHS = thuMucCon(root, 'THEO HỒ SƠ CÔNG VIỆC');
  const links = sh.getRange(2, C.pdf, sh.getLastRow() - 1, 1).getRichTextValues();
  const val = sh.getRange(2, 1, sh.getLastRow() - 1, COT.length).getValues();
  let n = 0;
  for (let i = 0; i < val.length; i++) {
    const ma = String(val[i][C.mahs - 1] || '').trim();
    const m = String(links[i][0].getLinkUrl() || '').match(/\/d\/([\w-]+)/);
    if (!ma || !m) continue;
    const f = thuMucCon(fHS, ma);
    const file = DriveApp.getFileById(m[1]);
    const daCo = f.getFilesByName(file.getName()).hasNext();
    if (!daCo) { f.createShortcut(file.getId()); n++; }
  }
  try { ss().toast('Đã gom ' + n + ' phiếu theo mã hồ sơ.'); } catch (e) {}
}

/* =====================================================================
 * THEO DÕI BẢO HÀNH – mỗi lỗi một dòng, đóng khi kiểm tra sau bảo hành đạt
 * ===================================================================== */
const TAB_BH = 'Theo dõi bảo hành';
const TAB_NT = 'Nhà thầu';
const TZ = 'Asia/Ho_Chi_Minh';
const APP_URL = 'https://caobkdn.github.io/bienban/';
const BH_COT = ['Mã lỗi', 'Số phiếu yêu cầu', 'Ngày lập', 'Ngày gửi nhà thầu', 'Mức độ', 'Hạn xử lý', 'Công trình / tòa', 'Vị trí',
  'Thiết bị', 'Nội dung lỗi', 'Yêu cầu xử lý', 'Nhà thầu', 'Người lập', 'Trạng thái', 'Ngày đóng', 'Số ngày xử lý', 'Người đóng',
  'Phiếu kiểm tra', 'Kết quả kiểm tra', 'Ảnh trước', 'Ảnh sau', 'Ghi chú', 'Lần nhắc cuối'];
const B = { ma: 1, so: 2, lap: 3, gui: 4, md: 5, han: 6, ct: 7, vt: 8, tb: 9, nd: 10, yc: 11, nt: 12, nl: 13, tt: 14, dong: 15,
  songay: 16, nguoidong: 17, pkt: 18, kq: 19, at: 20, as: 21, gc: 22, nhac: 23 };
const BH_TT = ['Đã gửi nhà thầu', 'Nhà thầu đang xử lý', 'Mở lại', 'Đã đóng', 'Hủy'];
const MUCDO = { khan: ['Khẩn', 1], thuong: ['Thường', 3], lon: ['Lớn', 7] };

function setupBaoHanh() {
  const book = ss();
  let sh = book.getSheetByName(TAB_BH) || book.insertSheet(TAB_BH, 1);
  if (sh.getLastRow() === 0) {
    sh.appendRow(BH_COT);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, BH_COT.length).setFontWeight('bold').setBackground('#D9E2F3').setWrap(true);
    sh.setColumnWidths(1, BH_COT.length, 120);
    sh.setColumnWidth(B.nd, 260); sh.setColumnWidth(B.vt, 180); sh.setColumnWidth(B.tb, 180);
    sh.getRange(2, B.tt, 3000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(BH_TT, true).build());
    sh.getRange(2, B.lap, 3000, 1).setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange(2, B.gui, 3000, 1).setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange(2, B.han, 3000, 1).setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange(2, B.dong, 3000, 1).setNumberFormat('dd/MM/yyyy HH:mm');
    sh.hideColumns(B.at, 2);
    // tô màu: đỏ khi quá hạn chưa đóng, xanh khi đã đóng
    const rg = sh.getRange('A2:W3000');
    const rules = sh.getConditionalFormatRules();
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$N2="Đã đóng"').setBackground('#E6F4EA').setRanges([rg]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($F2<>"",$F2<NOW(),$N2<>"Đã đóng",$N2<>"Hủy")').setBackground('#FCE8E6').setRanges([rg]).build());
    sh.setConditionalFormatRules(rules);
  }
  let nt = book.getSheetByName(TAB_NT) || book.insertSheet(TAB_NT);
  if (nt.getLastRow() === 0) {
    nt.appendRow(['Tên nhà thầu', 'Hạng mục phụ trách', 'Người liên hệ', 'Điện thoại', 'Email', 'Bảo hành đến ngày', 'Ghi chú']);
    nt.setFrozenRows(1);
    nt.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#D9E2F3');
    nt.setColumnWidth(1, 260); nt.setColumnWidth(2, 220);
    nt.getRange(2, 6, 500, 1).setNumberFormat('dd/MM/yyyy');
  }
  canCfg('TELEGRAM_TOKEN', 'Mã bot Telegram lấy từ @BotFather (giữ kín, không chia sẻ sổ này)');
  canCfg('TELEGRAM_CHAT_ID', 'Tự điền khi chạy hàm layChatId()');
}
function canCfg(k, note) {
  const sh = ss().getSheetByName(TAB_CH);
  const v = sh.getDataRange().getValues();
  if (!v.some(r => r[0] === k)) sh.appendRow([k, '', note || '']);
}

function nhaThau() {
  const sh = ss().getSheetByName(TAB_NT);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().filter(r => String(r[0]).trim()).map(r => ({
    ten: String(r[0]).trim(), hangmuc: String(r[1] || ''), lienhe: String(r[2] || ''), dt: String(r[3] || ''),
    han: r[5] instanceof Date ? r[5].getTime() : null
  }));
}

const ms = d => d instanceof Date ? d.getTime() : (d ? new Date(d).getTime() : null);
const fmt = (d, f) => d ? Utilities.formatDate(new Date(d), TZ, f || 'dd/MM/yyyy HH:mm') : '';
const htmlEsc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function bhRows() {
  const sh = ss().getSheetByName(TAB_BH);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, BH_COT.length).getValues().map((r, i) => ({ row: i + 2, r: r }));
}
function bhObj(x) {
  const r = x.r;
  return { ma: r[B.ma - 1], so: r[B.so - 1], lap: ms(r[B.lap - 1]), gui: ms(r[B.gui - 1]), md: r[B.md - 1], han: ms(r[B.han - 1]),
    ct: r[B.ct - 1], vt: r[B.vt - 1], tb: r[B.tb - 1], nd: r[B.nd - 1], yc: r[B.yc - 1], nt: r[B.nt - 1], nl: r[B.nl - 1],
    tt: r[B.tt - 1], dong: ms(r[B.dong - 1]), kq: r[B.kq - 1], gc: r[B.gc - 1], coAnh: !!r[B.at - 1] };
}
const dangMo = o => o.tt !== 'Đã đóng' && o.tt !== 'Hủy';

function thuMucAnh() {
  const root = DriveApp.getFolderById(cfg('THU_MUC_GOC_ID'));
  return thuMucCon(thuMucCon(root, 'ẢNH BẢO HÀNH'), String(new Date().getFullYear()));
}
function luuAnh(b64, ten) {
  if (!b64) return '';
  const f = thuMucAnh().createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', ten.replace(/[\\/:*?"<>|#%]/g, '-') + '.jpg'));
  return f.getId();
}

/* Ghi các lỗi của một phiếu yêu cầu vào danh sách theo dõi */
function ghiLoiBaoHanh(soPhieu, req, u) {
  const sh = ss().getSheetByName(TAB_BH);
  const now = new Date();
  const out = [];
  (req.items || []).forEach((it, i) => {
    const md = MUCDO[it.md] || MUCDO.thuong;
    const han = new Date(now.getTime() + md[1] * 86400000);
    const ma = soPhieu.split('/')[0] + '-' + (i + 1) + '/YCBH/' + soPhieu.split('/').pop();
    const anh = luuAnh(it.anh, ma + ' truoc');
    sh.appendRow([ma, soPhieu, now, now, md[0], han, req.congtrinh || '', it.vitri || '', it.thietbi || '', it.noidung || '',
      it.yc || '', req.nhathau || '', u.ten, 'Đã gửi nhà thầu', '', '', '', '', '', anh, '', '', '']);
    out.push({ ma: ma, md: md[0], han: han.getTime(), tb: it.thietbi, vt: it.vitri, nd: it.noidung });
  });
  if (out.length) {
    tg('<b>Phiếu yêu cầu bảo hành mới ' + htmlEsc(soPhieu) + '</b>\n' +
      (req.nhathau ? 'Nhà thầu: ' + htmlEsc(req.nhathau) + '\n' : '') + 'Người lập: ' + htmlEsc(u.ten) + '\n' +
      out.map(o => '• ' + htmlEsc(o.ma) + ' – ' + htmlEsc([o.tb, o.vt].filter(Boolean).join(', ')) + ': ' + htmlEsc(o.nd) +
        ' <i>(' + o.md + ', hạn ' + fmt(o.han) + ')</i>').join('\n'));
  }
  return out;
}

/* Đóng hoặc mở lại lỗi theo phiếu kiểm tra sau bảo hành */
function dongLoiBaoHanh(soPhieu, req, u) {
  const sh = ss().getSheetByName(TAB_BH);
  const rows = bhRows();
  const now = new Date();
  const kq = [];
  (req.closes || []).forEach(c => {
    const x = rows.find(y => y.r[B.ma - 1] === c.ma);
    if (!x) return;
    const o = bhObj(x);
    const anh = luuAnh(c.anhSau, c.ma + ' sau');
    if (anh) sh.getRange(x.row, B.as).setValue(anh);
    sh.getRange(x.row, B.pkt).setValue(soPhieu);
    if (c.kq === 'dat') {
      sh.getRange(x.row, B.tt).setValue('Đã đóng');
      sh.getRange(x.row, B.dong).setValue(now);
      sh.getRange(x.row, B.songay).setValue(Math.round((now.getTime() - (o.gui || o.lap)) / 864e5 * 10) / 10);
      sh.getRange(x.row, B.nguoidong).setValue(u.ten);
      sh.getRange(x.row, B.kq).setValue('Đạt');
    } else {
      const md = Object.values(MUCDO).find(m => m[0] === o.md) || MUCDO.thuong;
      sh.getRange(x.row, B.tt).setValue('Mở lại');
      sh.getRange(x.row, B.kq).setValue('Chưa đạt');
      sh.getRange(x.row, B.han).setValue(new Date(now.getTime() + md[1] * 86400000));
    }
    if (c.ghichu) themGhiChu(sh, x.row, u.ten, c.ghichu);
    kq.push({ ma: c.ma, dat: c.kq === 'dat', tb: o.tb, vt: o.vt });
  });
  if (kq.length) {
    tg('<b>Kiểm tra sau bảo hành – phiếu ' + htmlEsc(soPhieu) + '</b>\nNgười kiểm tra: ' + htmlEsc(u.ten) + '\n' +
      kq.map(k => (k.dat ? 'ĐẠT, đã đóng: ' : 'CHƯA ĐẠT, mở lại: ') + htmlEsc(k.ma) + ' – ' + htmlEsc([k.tb, k.vt].filter(Boolean).join(', '))).join('\n'));
  }
  return kq;
}
function themGhiChu(sh, row, ten, text) {
  const cu = String(sh.getRange(row, B.gc).getValue() || '');
  sh.getRange(row, B.gc).setValue((cu ? cu + '\n' : '') + fmt(new Date(), 'dd/MM HH:mm') + ' ' + ten + ': ' + text);
}

/* Yêu cầu từ ứng dụng */
function dsViec() {
  const all = bhRows().map(bhObj);
  const mo = all.filter(dangMo);
  const now = Date.now(), thang = new Date(); thang.setDate(1); thang.setHours(0, 0, 0, 0);
  return { ok: true, items: mo, nhathau: nhaThau(),
    dem: { mo: mo.length, quaHan: mo.filter(o => o.han && o.han < now).length, sapDen: mo.filter(o => o.han && o.han >= now && o.han - now < 864e5).length,
      dongThang: all.filter(o => o.tt === 'Đã đóng' && o.dong >= thang.getTime()).length } };
}
function capNhatViec(req, u) {
  const sh = ss().getSheetByName(TAB_BH);
  const x = bhRows().find(y => y.r[B.ma - 1] === req.ma);
  if (!x) return { ok: false, loi: 'Không tìm thấy lỗi ' + req.ma };
  if (req.tt && BH_TT.includes(req.tt) && req.tt !== 'Đã đóng') sh.getRange(x.row, B.tt).setValue(req.tt);
  if (req.ghichu) themGhiChu(sh, x.row, u.ten, req.ghichu);
  return { ok: true };
}
function chiTietViec(req) {
  const x = bhRows().find(y => y.r[B.ma - 1] === req.ma);
  if (!x) return { ok: false, loi: 'Không tìm thấy lỗi ' + req.ma };
  const o = bhObj(x);
  const id = x.r[B.at - 1];
  if (id) { try { o.anhTruoc = Utilities.base64Encode(DriveApp.getFileById(id).getBlob().getBytes()); } catch (e) {} }
  return { ok: true, item: o };
}

/* ---------- Telegram ---------- */
function tg(text) {
  const tk = cfg('TELEGRAM_TOKEN'), id = cfg('TELEGRAM_CHAT_ID');
  if (!tk || !id) return false;
  try {
    const r = UrlFetchApp.fetch('https://api.telegram.org/bot' + tk + '/sendMessage', { method: 'post', contentType: 'application/json',
      payload: JSON.stringify({ chat_id: id, text: text.slice(0, 4000), parse_mode: 'HTML', disable_web_page_preview: true }), muteHttpExceptions: true });
    return r.getResponseCode() === 200;
  } catch (e) { return false; }
}
/* Thêm bot vào nhóm Telegram, gửi một tin bất kỳ trong nhóm, rồi chạy hàm này */
function layChatId() {
  const tk = cfg('TELEGRAM_TOKEN');
  if (!tk) throw new Error('Chưa điền TELEGRAM_TOKEN trong trang Cấu hình');
  const r = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + tk + '/getUpdates', { muteHttpExceptions: true }).getContentText());
  const chats = (r.result || []).map(u => (u.message || u.my_chat_member || u.channel_post || {}).chat).filter(Boolean);
  const nhom = chats.reverse().find(c => c.type === 'group' || c.type === 'supergroup') || chats[0];
  if (!nhom) throw new Error('Chưa thấy tin nhắn nào. Thêm bot vào nhóm, gửi một tin trong nhóm rồi chạy lại.');
  setCfg('TELEGRAM_CHAT_ID', String(nhom.id));
  tg('Đã kết nối bot nhắc việc bảo hành của Ban quản lý tòa nhà với nhóm <b>' + htmlEsc(nhom.title || nhom.first_name || '') + '</b>.');
  return nhom.id;
}
/* Nhắc việc mỗi sáng: lỗi quá hạn và lỗi đến hạn trong 24 giờ */
function nhacViec() {
  const sh = ss().getSheetByName(TAB_BH);
  const now = Date.now();
  const xs = bhRows().filter(x => dangMo(bhObj(x)));
  const qua = xs.filter(x => ms(x.r[B.han - 1]) < now), sap = xs.filter(x => { const h = ms(x.r[B.han - 1]); return h >= now && h - now < 864e5; });
  if (!qua.length && !sap.length) { tg('Bảo hành sáng ' + fmt(new Date(), 'dd/MM') + ': không có lỗi quá hạn. Đang mở ' + xs.length + ' lỗi.'); return; }
  const line = x => { const o = bhObj(x); const n = Math.floor((now - o.han) / 864e5);
    return '• <b>' + htmlEsc(o.ma) + '</b> – ' + htmlEsc([o.tb, o.vt].filter(Boolean).join(', ')) + ': ' + htmlEsc(o.nd) +
      '\n   Nhà thầu: ' + htmlEsc(o.nt || 'chưa ghi') + ' · hạn ' + fmt(o.han) + (o.han < now ? ' · <b>quá ' + (n >= 1 ? n + ' ngày' : 'hạn') + '</b>' : ''); };
  tg('<b>NHẮC VIỆC BẢO HÀNH ' + fmt(new Date(), 'dd/MM/yyyy') + '</b>\n' +
    (qua.length ? '\n<b>Quá hạn (' + qua.length + '):</b>\n' + qua.map(line).join('\n') + '\n' : '') +
    (sap.length ? '\n<b>Đến hạn trong 24 giờ (' + sap.length + '):</b>\n' + sap.map(line).join('\n') + '\n' : '') +
    '\nĐang mở tổng cộng ' + xs.length + ' lỗi. Xem và đóng lỗi: ' + APP_URL + '#viec');
  qua.concat(sap).forEach(x => sh.getRange(x.row, B.nhac).setValue(new Date()));
}
/* Chạy một lần để bật nhắc việc lúc 7 giờ 30 sáng hằng ngày */
function caiNhacViec() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'nhacViec').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('nhacViec').timeBased().everyDays(1).atHour(7).nearMinute(30).inTimezone(TZ).create();
}
function thuTelegram() { return tg('Thử bot nhắc việc bảo hành – Ban quản lý tòa nhà SUG.'); }
