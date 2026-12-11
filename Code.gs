/**
 * Shadowing – phần lưu trữ (Google Apps Script gắn với Google Sheet)
 * Phiên bản 2: nhiều cô, kho bài theo cấp độ.
 *
 * Cập nhật (khi đã có bản cũ):
 * 1. Mở Google Sheet "Shadowing" > Tiện ích mở rộng > Apps Script.
 * 2. Xoá hết mã cũ, dán toàn bộ file này vào, đặt lại ADMIN_PIN, bấm Lưu.
 * 3. Triển khai > Quản lý các bản triển khai > bấm biểu tượng bút chì >
 *    Phiên bản: "Phiên bản mới" > Triển khai. (Giữ nguyên URL cũ.)
 */

const ADMIN_PIN = '2468'; // <- mã PIN quản trị của Mai (đổi mã này)

function sheet_(name, header) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); }
  else if (sh.getLastColumn() < header.length) sh.getRange(1, 1, 1, header.length).setValues([header]);
  return sh;
}
const lessonsSheet_ = () => sheet_('Bai_hoc', ['id', 'tieu_de', 'cau_mau', 'ngay_tao', 'cap_do']);
const resultsSheet_ = () => sheet_('Ket_qua', ['thoi_gian', 'hoc_sinh', 'bai_id', 'bai', 'cau_so', 'cau_mau', 'nghe_duoc', 'diem', 'tu_sai', 'ma_lop', 'cap_do']);
const teachersSheet_ = () => sheet_('Giao_vien', ['ma_lop', 'ten_co', 'pin']);

const json_ = obj => ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
const code_ = s => String(s || '').trim().toUpperCase();
const rows_ = sh => sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();

function lessons_() {
  return rows_(lessonsSheet_()).filter(r => r[0]).map(r => ({
    id: String(r[0]), title: String(r[1]),
    sentences: String(r[2]).split('\n').map(s => s.trim()).filter(Boolean),
    level: String(r[4] || '').trim()
  }));
}
function teachers_() {
  return rows_(teachersSheet_()).filter(r => r[0]).map(r => ({ code: code_(r[0]), name: String(r[1]), pin: String(r[2]).trim() }));
}
function results_(lop) {
  return rows_(resultsSheet_()).filter(r => r[1] && (lop == null || code_(r[9]) === lop)).map(r => ({
    time: r[0] ? new Date(r[0]).toISOString() : '', student: String(r[1]), lessonId: String(r[2]),
    lesson: String(r[3]), idx: Number(r[4]), sentence: String(r[5]), heard: String(r[6]),
    score: Number(r[7]), wrong: String(r[8]), lop: code_(r[9]), level: String(r[10] || '')
  }));
}
// Trả về {role:'admin'} hoặc {role:'teacher', code, name} hoặc null
function auth_(lop, pin) {
  pin = String(pin || '').trim(); lop = code_(lop);
  if (!lop || lop === 'ADMIN') return pin === ADMIN_PIN ? { role: 'admin', name: 'Quản trị' } : null;
  const t = teachers_().find(x => x.code === lop);
  if (t && t.pin && t.pin === pin) return { role: 'teacher', code: t.code, name: t.name };
  if (t && pin === ADMIN_PIN) return { role: 'teacher', code: t.code, name: t.name };
  return null;
}
const findRow_ = (sh, id, norm) => {
  if (sh.getLastRow() < 2) return -1;
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => norm(r[0]));
  const i = ids.indexOf(norm(id)); return i < 0 ? -1 : i + 2;
};

function doGet(e) {
  const p = e.parameter || {};
  if (p.action === 'login') {
    const a = auth_(p.lop, p.pin);
    return json_(a ? { ok: true, role: a.role, name: a.name, code: a.code || '' } : { ok: false, error: 'Sai mã lớp hoặc mã PIN' });
  }
  if (p.action === 'results') {
    const a = auth_(p.lop, p.pin);
    if (!a) return json_({ ok: false, error: 'Sai mã lớp hoặc mã PIN' });
    const out = { ok: true, role: a.role, lessons: lessons_(), results: results_(a.role === 'admin' ? null : a.code) };
    out.teachers = a.role === 'admin' ? teachers_() : [];
    return json_(out);
  }
  // Mặc định: danh sách bài cho học sinh (+ tên cô nếu có mã lớp)
  const out = { ok: true, lessons: lessons_() };
  if (p.lop) { const t = teachers_().find(x => x.code === code_(p.lop)); out.teacher = t ? t.name : ''; }
  return json_(out);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    if (d.action === 'submit') {
      const name = String(d.student || '').trim().slice(0, 60);
      if (!name || !Array.isArray(d.items)) return json_({ ok: false, error: 'Thiếu tên hoặc bài làm' });
      const now = new Date(), sh = resultsSheet_();
      const rows = d.items.slice(0, 100).map(it => [
        now, name, String(d.lessonId || ''), String(d.lesson || '').slice(0, 200),
        Number(it.idx) + 1, String(it.sentence || '').slice(0, 1000), String(it.heard || '').slice(0, 1000),
        Math.max(0, Math.min(100, Math.round(Number(it.score) || 0))), String(it.wrong || '').slice(0, 500),
        code_(d.lop).slice(0, 30), String(d.level || '').slice(0, 30)
      ]);
      if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 11).setValues(rows);
      return json_({ ok: true, saved: rows.length });
    }
    const a = auth_(d.lop, d.pin);
    if (!a || a.role !== 'admin') return json_({ ok: false, error: 'Chỉ quản trị mới làm được việc này' });
    if (d.action === 'saveLesson') {
      const sh = lessonsSheet_();
      const sentences = (d.sentences || []).map(s => String(s).trim()).filter(Boolean).slice(0, 80).join('\n');
      const title = String(d.title || 'Bài mới').slice(0, 200), level = String(d.level || '').trim().slice(0, 30);
      const at = d.id ? findRow_(sh, d.id, String) : -1;
      if (at > 0) { sh.getRange(at, 2, 1, 2).setValues([[title, sentences]]); sh.getRange(at, 5).setValue(level); return json_({ ok: true, id: d.id }); }
      const id = 'b' + Date.now().toString(36);
      sh.appendRow([id, title, sentences, new Date(), level]);
      return json_({ ok: true, id });
    }
    if (d.action === 'deleteLesson') {
      const sh = lessonsSheet_(), at = findRow_(sh, d.id, String);
      if (at > 0) sh.deleteRow(at);
      return json_({ ok: true });
    }
    if (d.action === 'saveTeacher') {
      const code = code_(d.code).replace(/[^A-Z0-9_-]/g, '').slice(0, 20), name = String(d.name || '').trim().slice(0, 60), pin = String(d.tpin || '').trim().slice(0, 20);
      if (!code || code === 'ADMIN' || !name || pin.length < 4) return json_({ ok: false, error: 'Cần mã lớp (chữ, số), tên cô và PIN ít nhất 4 ký tự' });
      const sh = teachersSheet_(), at = findRow_(sh, code, code_);
      if (at > 0) sh.getRange(at, 1, 1, 3).setValues([[code, name, "'" + pin]]); else sh.appendRow([code, name, "'" + pin]);
      return json_({ ok: true });
    }
    if (d.action === 'deleteTeacher') {
      const sh = teachersSheet_(), at = findRow_(sh, d.code, code_);
      if (at > 0) sh.deleteRow(at);
      return json_({ ok: true });
    }
    return json_({ ok: false, error: 'Không rõ yêu cầu' });
  } finally {
    lock.releaseLock();
  }
}
