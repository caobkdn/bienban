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
    if (req.action === 'hello') return out({ ok: true, ten: u.ten, email: u.email, quyen: u.quyen, danhmuc: danhMuc() });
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
  return { ok: true, so: v[C.so - 1], url: file.getUrl(), thuMuc: nam + ' / ' + L[0] + ' ' + L[1] };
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
