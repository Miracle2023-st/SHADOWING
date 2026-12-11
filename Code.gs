/**
 * Shadowing – phần lưu trữ (Google Apps Script gắn với Google Sheet)
 * Phiên bản 4: mỗi lần giao bài là một link riêng.
 *
 * Cập nhật:
 * 1. Google Sheet > Tiện ích mở rộng > Apps Script. Xoá hết mã cũ, dán file này, đặt ADMIN_PIN, bấm Lưu.
 * 2. Triển khai > Tuỳ chọn triển khai mới > Ứng dụng web; Thực thi: Tôi; Truy cập: Bất kỳ ai > Triển khai.
 * 3. Gửi URL ứng dụng web mới cho Claude.
 */

const ADMIN_PIN = '2468'; // <- mã PIN quản trị (đổi mã này)
const VERSION = 4;

function sheet_(name, header) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); }
  else if (sh.getLastColumn() < header.length) sh.getRange(1, 1, 1, header.length).setValues([header]);
  return sh;
}
const lessonsSheet_ = () => sheet_('Bai_hoc', ['id', 'tieu_de', 'cau_mau', 'ngay_tao', 'cap_do']);
const resultsSheet_ = () => sheet_('Ket_qua', ['thoi_gian', 'hoc_sinh', 'bai_id', 'bai', 'cau_so', 'cau_mau', 'nghe_duoc', 'diem', 'tu_sai', 'ma_giao_bai', 'cap_do']);
const assignSheet_ = () => sheet_('Giao_bai', ['ma_giao_bai', 'ma_xem_diem', 'bai_id', 'bai', 'cap_do', 'lop', 'ngay_tao']);

const json_ = obj => ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
const rows_ = sh => sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
const iso_ = v => v ? new Date(v).toISOString() : '';
const rand_ = n => Utilities.getUuid().replace(/-/g, '').slice(0, n);

function lessons_() {
  return rows_(lessonsSheet_()).filter(r => r[0]).map(r => ({
    id: String(r[0]), title: String(r[1]),
    sentences: String(r[2]).split('\n').map(s => s.trim()).filter(Boolean),
    level: String(r[4] || '').trim()
  }));
}
function assigns_() {
  return rows_(assignSheet_()).filter(r => r[0]).map(r => ({
    id: String(r[0]), key: String(r[1]), lessonId: String(r[2]), lesson: String(r[3]), level: String(r[4]), cls: String(r[5]), created: iso_(r[6])
  }));
}
function results_(gid) {
  return rows_(resultsSheet_()).filter(r => r[1] && (gid == null || String(r[9]) === gid)).map(r => ({
    time: iso_(r[0]), student: String(r[1]), lessonId: String(r[2]), lesson: String(r[3]), idx: Number(r[4]),
    sentence: String(r[5]), heard: String(r[6]), score: Number(r[7]), wrong: String(r[8]), gid: String(r[9] || ''), level: String(r[10] || '')
  }));
}
const pub_ = a => ({ id: a.id, lessonId: a.lessonId, lesson: a.lesson, level: a.level, cls: a.cls, created: a.created });
const findRow_ = (sh, id) => {
  if (sh.getLastRow() < 2) return -1;
  const i = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0])).indexOf(String(id));
  return i < 0 ? -1 : i + 2;
};

function doGet(e) {
  const p = e.parameter || {};
  if (p.action === 'assignment') { // cho học sinh
    const a = assigns_().find(x => x.id === p.id);
    if (!a) return json_({ ok: false, error: 'Không tìm thấy bài được giao' });
    return json_({ ok: true, version: VERSION, assignment: pub_(a), lesson: lessons_().find(l => l.id === a.lessonId) || null });
  }
  if (p.action === 'results') { // link xem điểm của cô
    const a = assigns_().find(x => x.id === p.id);
    if (!a || a.key !== String(p.key || '')) return json_({ ok: false, error: 'Link xem điểm không đúng' });
    return json_({ ok: true, version: VERSION, assignment: pub_(a), lesson: lessons_().find(l => l.id === a.lessonId) || null, results: results_(a.id) });
  }
  if (p.action === 'admin') {
    if (String(p.pin || '').trim() !== ADMIN_PIN) return json_({ ok: false, error: 'Sai mã PIN quản trị' });
    return json_({ ok: true, version: VERSION, lessons: lessons_(), assignments: assigns_(), results: results_(null) });
  }
  return json_({ ok: true, version: VERSION, lessons: lessons_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    if (d.action === 'createAssignment') {
      const l = lessons_().find(x => x.id === String(d.lessonId));
      const cls = String(d.cls || '').trim().slice(0, 60);
      if (!l) return json_({ ok: false, error: 'Không tìm thấy bài đọc' });
      if (!cls) return json_({ ok: false, error: 'Cần nhập tên lớp' });
      const a = { id: 'g' + rand_(9), key: rand_(20) };
      assignSheet_().appendRow([a.id, a.key, l.id, l.title, l.level, cls, new Date()]);
      return json_({ ok: true, id: a.id, key: a.key });
    }
    if (d.action === 'submit') {
      const a = assigns_().find(x => x.id === String(d.gid));
      if (!a) return json_({ ok: false, error: 'Link bài tập không đúng, em hỏi lại cô nhé' });
      const name = String(d.student || '').trim().slice(0, 60);
      if (!name || !Array.isArray(d.items)) return json_({ ok: false, error: 'Thiếu tên hoặc bài làm' });
      const now = new Date(), sh = resultsSheet_();
      const rows = d.items.slice(0, 100).map(it => [
        now, name, a.lessonId, a.lesson, Number(it.idx) + 1, String(it.sentence || '').slice(0, 1000), String(it.heard || '').slice(0, 1000),
        Math.max(0, Math.min(100, Math.round(Number(it.score) || 0))), String(it.wrong || '').slice(0, 500), a.id, a.level
      ]);
      if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 11).setValues(rows);
      return json_({ ok: true, saved: rows.length });
    }
    if (String(d.pin || '').trim() !== ADMIN_PIN) return json_({ ok: false, error: 'Sai mã PIN quản trị' });
    if (d.action === 'saveLesson') {
      const sh = lessonsSheet_();
      const sentences = (d.sentences || []).map(s => String(s).trim()).filter(Boolean).slice(0, 80).join('\n');
      const title = String(d.title || 'Bài mới').slice(0, 200), level = String(d.level || '').trim().slice(0, 30);
      const at = d.id ? findRow_(sh, d.id) : -1;
      if (at > 0) { sh.getRange(at, 2, 1, 2).setValues([[title, sentences]]); sh.getRange(at, 5).setValue(level); return json_({ ok: true, id: d.id }); }
      const id = 'b' + Date.now().toString(36);
      sh.appendRow([id, title, sentences, new Date(), level]);
      return json_({ ok: true, id });
    }
    if (d.action === 'deleteLesson') {
      const sh = lessonsSheet_(), at = findRow_(sh, d.id);
      if (at > 0) sh.deleteRow(at);
      return json_({ ok: true });
    }
    return json_({ ok: false, error: 'Không rõ yêu cầu' });
  } finally {
    lock.releaseLock();
  }
}
