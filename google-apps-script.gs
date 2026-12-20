// Dán vào Google Apps Script của một Google Sheets thuộc tài khoản giáo viên.
// Trang tính 1: kết quả trắc nghiệm. Trang "TienDo": tiến độ học của từng tài khoản (tự tạo).
// Chỉ điền nếu Apps Script KHÔNG mở từ trong Google Sheet. ID là đoạn giữa /d/ và /edit trong link Sheet.
const SHEET_ID = '17FyQFTifFzxzIi4N86AUnuQ1GvhrzHfedE2v1_s7H0s';
function laySheet() {
  const a = SpreadsheetApp.getActiveSpreadsheet();
  if (a) return a;
  if (SHEET_ID) return SpreadsheetApp.openById(SHEET_ID);
  throw new Error('Script chưa gắn với Google Sheet: hãy mở Apps Script từ menu Tiện ích mở rộng trong Sheet, hoặc điền SHEET_ID');
}
const KEY = 'PT-0E2E-06BA-9A77'; // mã giáo viên dùng để xem kết quả trên trang. Chỉ giáo viên được biết
const q = v => /^[=+\-@]/.test(String(v)) ? "'" + v : v;
// Ép Google Sheets lưu dưới dạng văn bản (không tự đổi "05/12/2026" hay "10-1" thành kiểu ngày, tránh lệch ngày/tháng khi đồng bộ)
const tx = v => "'" + String(v == null ? '' : v);
const COUNSELOR_EMAIL = ''; // (tùy chọn) email giáo viên tâm lý để nhận thông báo ngay mỗi khi có thư mới; để trống nếu chỉ muốn xem trong Google Sheets
const out = s => ContentService.createTextOutput(s);

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    return handlePost(e);
  } catch (err) {
    return out('error: ' + err);
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function handlePost(e) {
  if (!e.postData || e.postData.contents.length > 20000) return out('too big');
  const r = JSON.parse(e.postData.contents);
  const ss = laySheet();

  // Tiến độ học: mỗi tài khoản 1 dòng, cập nhật liên tục
  if (r.k == 'prog') {
    const s = r.snap || {};
    const key = String(s.key || '').slice(0, 100);
    if (!key) return out('no key');
    const sh = ss.getSheetByName('TienDo') || ss.insertSheet('TienDo');
    if (sh.getLastRow() == 0) sh.appendRow(['Cập nhật', 'Tài khoản', 'Họ tên', 'Vai trò', 'Tiến độ %', 'Vị trí gần nhất', 'Dữ liệu (JSON)']);
    {
      let row = -1;
      const n = sh.getLastRow() - 1;
      if (n > 0) {
        const vals = sh.getRange(2, 2, n, 1).getValues();
        for (let i = 0; i < n; i++) if (String(vals[i][0]) === key) { row = i + 2; break; }
      }
      const g = s.pg || {};
      const rec = [new Date(), q(key), q(String(s.name || '').slice(0, 60)), q(s.role || 'HS'), Number(g.pct) || 0, q(String(g.l || '').slice(0, 120)), JSON.stringify(s)];
      if (row > 0) sh.getRange(row, 1, 1, 7).setValues([rec]); else sh.appendRow(rec);
    }
    return out('ok');
  }

  // Khảo sát trước/sau (10 câu): mỗi học sinh + giai đoạn 1 dòng, ghép cặp theo Tài khoản
  if (r.k == 'survey') {
    const v = r.rec || {};
    const id = String(v.studentId || '').slice(0, 100), st = v.stage == 'post' ? 'post' : 'pre';
    if (!id || !Array.isArray(v.answers) || v.answers.length != 10) return out('bad');
    const sh = ss.getSheetByName('KhaoSat') || ss.insertSheet('KhaoSat');
    if (sh.getLastRow() == 0) sh.appendRow(['Cập nhật', 'Tài khoản', 'Giai đoạn', 'Họ tên', 'Cấp', 'Lớp', 'Điểm TB', 'Q1', 'Q2', 'Q3', 'Q4', 'Q5', 'Q6', 'Q7', 'Q8', 'Q9', 'Q10', 'Số NV thực tế', 'Đạt trắc nghiệm', 'Dữ liệu (JSON)']);
    {
      let row = -1;
      const n = sh.getLastRow() - 1;
      if (n > 0) {
        const vals = sh.getRange(2, 2, n, 2).getValues();
        for (let i = 0; i < n; i++) if (String(vals[i][0]) === id && String(vals[i][1]) === st) { row = i + 2; break; }
      }
      const a = v.answers.map(x => Math.max(1, Math.min(5, Number(x) || 1)));
      const rec = [new Date(), q(id), st, q(String(v.name || '').slice(0, 60)), v.level == 't' ? 'THPT' : 'THCS', q(String(v.cls || '').slice(0, 10)), Number(v.avgScore) || 0].concat(a, [Number(v.nt) || 0, v.pass ? 'Có' : 'Chưa', JSON.stringify(v)]);
      if (row > 0) sh.getRange(row, 1, 1, rec.length).setValues([rec]); else sh.appendRow(rec);
    }
    return out('ok');
  }

  // Hộp thư tâm lý học đường (trang "HopThuTamLy"): chỉ giáo viên có quyền vào Google Sheets mới đọc được
  if (r.k == 'psy') {
    const detail = String(r.detail || '').slice(0, 2000);
    if (!detail) return out('bad');
    const sh = ss.getSheetByName('HopThuTamLy') || ss.insertSheet('HopThuTamLy');
    if (sh.getLastRow() == 0) sh.appendRow(['Thời gian', 'Người gửi', 'Vấn đề', 'Mức độ', 'Nội dung chia sẻ']);
    const who = String(r.studentName || 'Học sinh ẩn danh').slice(0, 120), topic = String(r.topic || '').slice(0, 80), urg = String(r.urgency || '').slice(0, 20);
    sh.appendRow([new Date(), q(who), q(topic), q(urg), q(detail)]);
    if (COUNSELOR_EMAIL) {
      try {
        MailApp.sendEmail({ to: COUNSELOR_EMAIL, subject: '[Hộp thư Tâm lý - ' + urg + '] ' + topic, body: 'Người gửi: ' + who + '\nMức độ: ' + urg + '\nVấn đề: ' + topic + '\n\nNội dung:\n' + detail });
      } catch (err) {}
    }
    return out('ok');
  }

  // Kết quả trắc nghiệm (như cũ)
  const sh = ss.getSheets()[0];
  if (sh.getLastRow() == 0) sh.appendRow(['Thời gian', 'Họ tên', 'Lớp', 'Điểm', 'Tổng câu', 'Xếp loại', 'Ngày', 'Tài khoản', 'Vai trò']);
  sh.appendRow([new Date(), q(r.n), tx(r.c), r.s, r.t, q(r.r), tx(r.d), q(r.u), q(r.o)]);
  return out('ok');
}

function doGet(e) {
  const res = ContentService.createTextOutput().setMimeType(ContentService.MimeType.JSON);
  try {
    return handleGet(e, res);
  } catch (err) {
    return res.setContent(JSON.stringify({ error: 'server', msg: String(err) }));
  }
}

function handleGet(e, res) {
  const t = e && e.parameter && e.parameter.type;
  if (t && String(t).indexOf('acc_') == 0) return res.setContent(JSON.stringify(taiKhoan(t, e.parameter)));
  if (t == 'otp' || t == 'verify') return res.setContent(JSON.stringify(dangNhapGV(t, e.parameter.code, e.parameter.em)));
  if (!e || !e.parameter || e.parameter.key !== KEY) return res.setContent(JSON.stringify({ error: 'key' }));
  const ss = laySheet();

  if (e.parameter.type == 'email') {
    try { const to = guiBaoCaoEmail(e.parameter.to); return res.setContent(JSON.stringify({ ok: true, to: to })); }
    catch (err) { return res.setContent(JSON.stringify({ error: 'mail', msg: String(err.message || err) })); }
  }

  if (e.parameter.type == 'prog') {
    const sh = ss.getSheetByName('TienDo');
    if (!sh || sh.getLastRow() < 2) return res.setContent('[]');
    const v = sh.getRange(2, 7, sh.getLastRow() - 1, 1).getValues();
    const arr = [];
    v.forEach(x => { try { arr.push(JSON.parse(x[0])); } catch (err) {} });
    return res.setContent(JSON.stringify(arr));
  }

  if (e.parameter.type == 'psy') {
    const sh = ss.getSheetByName('HopThuTamLy');
    if (!sh || sh.getLastRow() < 2) return res.setContent('[]');
    const tz = ss.getSpreadsheetTimeZone();
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().slice(-300).reverse();
    return res.setContent(JSON.stringify(v.map(x => ({ t: x[0] instanceof Date ? Utilities.formatDate(x[0], tz, 'dd/MM/yyyy HH:mm') : String(x[0]), who: String(x[1]), topic: String(x[2]), urg: String(x[3]), detail: String(x[4]) }))));
  }

  if (e.parameter.type == 'survey') {
    const sh = ss.getSheetByName('KhaoSat');
    if (!sh || sh.getLastRow() < 2) return res.setContent('[]');
    const v = sh.getRange(2, 20, sh.getLastRow() - 1, 1).getValues();
    const arr = [];
    v.forEach(x => { try { arr.push(JSON.parse(x[0])); } catch (err) {} });
    return res.setContent(JSON.stringify(arr));
  }

  const tz = ss.getSpreadsheetTimeZone();
  const txt = v => v instanceof Date ? Utilities.formatDate(v, tz, 'dd/MM/yyyy') : v;
  const v = ss.getSheets()[0].getDataRange().getValues().slice(1).slice(-2000);
  return res.setContent(JSON.stringify(v.map(x => ({ n: x[1], c: x[2], s: x[3], t: x[4], r: x[5], d: txt(x[6]), u: x[7], o: x[8] }))));
}

// ===== Gửi báo cáo cho giáo viên qua email =====
const TEACHER_EMAIL = 'nguyenminhgiang1907@gmail.com'; // mọi báo cáo gửi về địa chỉ này

// Xuất mỗi trang tính thành 1 tệp CSV. Cố ý KHÔNG gửi "HopThuTamLy" (thư tâm sự riêng tư).
function guiBaoCaoEmail(email) {
  // Gửi về TEACHER_EMAIL, kèm email tài khoản giáo viên đang đăng nhập (nếu khác)
  let to = TEACHER_EMAIL;
  if (typeof email == 'string' && /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]{2,}$/.test(email) && email.toLowerCase() != to) to += ',' + email;
  const ss = laySheet();
  const cell = v => { let s = String(v).replace(/\r?\n/g, ' '); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  const files = ss.getSheets()
    .filter(sh => sh.getName() != 'HopThuTamLy' && sh.getName() != 'TaiKhoan' && sh.getLastRow() > 0)
    .map(sh => Utilities.newBlob('', 'text/csv', sh.getName() + '.csv')
      .setDataFromString('\uFEFF' + sh.getDataRange().getDisplayValues().map(r => r.map(cell).join(',')).join('\r\n'), 'UTF-8'));
  if (!files.length) throw new Error('Chưa có dữ liệu');
  MailApp.sendEmail({ to: to, subject: 'Báo cáo Trường học an toàn mạng', body: 'Kính gửi thầy/cô, báo cáo đính kèm.\nBảng tính: ' + ss.getUrl(), attachments: files });
  return to;
}

// Chạy tay MỘT lần nếu muốn tự động gửi vào sáng thứ Hai hằng tuần
function batGuiHangTuan() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() == 'guiBaoCaoEmail').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('guiBaoCaoEmail').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(7).create();
}

// ===== Mã tải Google Sheet: chấp nhận Token riêng của GV (cột Token ở sheet TaiKhoan), OTP 6 số, hoặc KEY =====
function dangNhapGV(type, code, em) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const c = CacheService.getScriptCache();
    if (type == 'otp') {
      if (c.get('otp_wait')) return { error: 'wait' };
      const otp = String(parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 7), 16) % 1000000 + 1000000).slice(1);
      MailApp.sendEmail({ to: TEACHER_EMAIL, subject: 'Mã tải Google Sheet: ' + otp, body: 'Mã tải Google Sheet của thầy/cô là ' + otp + ' (hết hạn sau 5 phút). Không chia sẻ mã này cho ai.' });
      c.put('otp', otp, 300); c.put('otp_try', '0', 300); c.put('otp_wait', '1', 60);
      return { ok: true };
    }
    const cd = String(code || '').trim();
    if (cd && cd === KEY) return { ok: true, key: KEY, email: TEACHER_EMAIL }; // dự phòng: nhập thẳng mã KEY
    // Kiểm tra Token riêng của tài khoản GV trong sheet TaiKhoan (cột 7: Token, hỗ trợ chuỗi rõ hoặc đã băm từ client)
    if (cd && em) {
      const email = String(em).trim().toLowerCase();
      const ss = laySheet();
      const sh = ss.getSheetByName('TaiKhoan');
      if (sh && sh.getLastRow() > 1 && sh.getLastColumn() >= 7) {
        const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues();
        const row = rows.find(r => String(r[0]).toLowerCase() === email && String(r[2]) === 'GV');
        const tok = row ? String(row[6] || '').trim() : '';
        if (tok && (cd === tok || ('pbkdf2:' + cd) === tok)) return { ok: true, key: KEY, email: email };
      }
    }
    const otp = c.get('otp'), n = Number(c.get('otp_try')) + 1;
    if (!otp || n > 5) return { error: 'code' };
    c.put('otp_try', String(n), 300);
    if (cd !== otp) return { error: 'code' };
    c.remove('otp');
    return { ok: true, key: KEY, email: TEACHER_EMAIL };
  } catch (err) {
    return { error: 'mail', msg: String(err.message || err) };
  } finally {
    lock.releaseLock();
  }
}

// ===== Tài khoản học sinh / giáo viên lưu trên Google Sheet (đăng nhập được ở mọi thiết bị) =====
// Sheet "TaiKhoan" chỉ lưu muối + mã băm mật khẩu (PBKDF2) + cột Token (cho GV), không lưu mật khẩu thật.
function taiKhoan(type, p) {
  const em = String(p.em || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(em) || em.length > 80) return { error: 'em' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = laySheet();
    let sh = ss.getSheetByName('TaiKhoan');
    if (!sh) { sh = ss.insertSheet('TaiKhoan'); sh.appendRow(['Email', 'Tên', 'Vai trò', 'Salt', 'Hash', 'Ngày tạo', 'Token']); sh.setFrozenRows(1); }
    const cols = Math.max(5, Math.min(7, sh.getLastColumn()));
    const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues() : [];
    const idx = rows.findIndex(r => String(r[0]).toLowerCase() == em);
    const row = idx < 0 ? null : rows[idx];
    const c = CacheService.getScriptCache(), fk = 'accf_' + em;
    if (type == 'acc_salt') return row ? { ok: true, salt: String(row[3]) } : { error: 'none' };
    if (type == 'acc_login') {
      if (!row) return { error: 'none' };
      const n = Number(c.get(fk) || 0);
      if (n >= 5) return { error: 'lock' };
      if (String(p.h) !== String(row[4])) { c.put(fk, String(n + 1), 300); return { error: 'bad' }; }
      c.remove(fk);
      return { ok: true, name: String(row[1]), role: String(row[2]) };
    }
    if (type == 'acc_put') {
      if (row) return { error: 'exists' };
      const q = v => { v = String(v || '').slice(0, 80); return /^[=+\-@]/.test(v) ? "'" + v : v; };
      const role = ['HS', 'GV', 'PH'].indexOf(p.role) >= 0 ? p.role : 'HS';
      if (!/^[A-Za-z0-9+\/=]{16,64}$/.test(String(p.salt)) || !/^[A-Za-z0-9+\/=]{40,48}$/.test(String(p.h))) return { error: 'format' };
      const tok = role == 'GV' && p.tok ? String(p.tok).slice(0, 120) : '';
      sh.appendRow([em, q(p.name), role, p.salt, p.h, new Date(), tok]);
      return { ok: true };
    }
    return { error: 'type' };
  } catch (err) {
    return { error: 'srv', msg: String(err.message || err) };
  } finally {
    lock.releaseLock();
  }
}
