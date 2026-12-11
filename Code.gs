/**
 * Shadowing – phần lưu trữ (Google Apps Script gắn với một Google Sheet)
 *
 * Cách cài (làm một lần):
 * 1. Mở Google Sheet mới > Tiện ích mở rộng > Apps Script.
 * 2. Xoá hết nội dung có sẵn, dán toàn bộ file này vào, bấm Lưu.
 * 3. Đổi mã PIN giáo viên ở dòng TEACHER_PIN bên dưới.
 * 4. Bấm Triển khai > Tuỳ chọn triển khai mới > Loại: Ứng dụng web.
 *    - Thực thi với tư cách: Tôi
 *    - Người có quyền truy cập: Bất kỳ ai
 *    Bấm Triển khai, cấp quyền, rồi sao chép "URL ứng dụng web".
 * 5. Gửi URL đó cho Claude (hoặc dán vào ô API_URL trong index.html).
 */

const TEACHER_PIN = '2468'; // <- đổi mã này

function sheet_(name, header) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(header);
    sh.setFrozenRows(1);
  }
  return sh;
}
const lessonsSheet_ = () => sheet_('Bai_hoc', ['id', 'tieu_de', 'cau_mau', 'ngay_tao']);
const resultsSheet_ = () => sheet_('Ket_qua', ['thoi_gian', 'hoc_sinh', 'bai_id', 'bai', 'cau_so', 'cau_mau', 'nghe_duoc', 'diem', 'tu_sai']);

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function lessons_() {
  const rows = lessonsSheet_().getDataRange().getValues().slice(1);
  return rows.filter(r => r[0]).map(r => ({
    id: String(r[0]), title: String(r[1]),
    sentences: String(r[2]).split('\n').map(s => s.trim()).filter(Boolean),
    created: r[3] ? new Date(r[3]).toISOString() : ''
  }));
}

function results_() {
  const rows = resultsSheet_().getDataRange().getValues().slice(1);
  return rows.filter(r => r[1]).map(r => ({
    time: r[0] ? new Date(r[0]).toISOString() : '', student: String(r[1]), lessonId: String(r[2]),
    lesson: String(r[3]), idx: Number(r[4]), sentence: String(r[5]), heard: String(r[6]),
    score: Number(r[7]), wrong: String(r[8])
  }));
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.action === 'results') {
    if (p.pin !== TEACHER_PIN) return json_({ ok: false, error: 'Sai mã PIN' });
    return json_({ ok: true, results: results_(), lessons: lessons_() });
  }
  if (p.action === 'checkpin') return json_({ ok: p.pin === TEACHER_PIN });
  return json_({ ok: true, lessons: lessons_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    if (d.action === 'submit') {
      const name = String(d.student || '').trim().slice(0, 60);
      if (!name || !Array.isArray(d.items)) return json_({ ok: false, error: 'Thiếu tên hoặc bài làm' });
      const now = new Date();
      const rows = d.items.slice(0, 100).map(it => [
        now, name, String(d.lessonId || ''), String(d.lesson || '').slice(0, 200),
        Number(it.idx) + 1, String(it.sentence || '').slice(0, 500), String(it.heard || '').slice(0, 500),
        Math.max(0, Math.min(100, Math.round(Number(it.score) || 0))), String(it.wrong || '').slice(0, 300)
      ]);
      if (rows.length) resultsSheet_().getRange(resultsSheet_().getLastRow() + 1, 1, rows.length, 9).setValues(rows);
      return json_({ ok: true, saved: rows.length });
    }
    if (d.pin !== TEACHER_PIN) return json_({ ok: false, error: 'Sai mã PIN' });
    if (d.action === 'saveLesson') {
      const sh = lessonsSheet_();
      const sentences = (d.sentences || []).map(s => String(s).trim()).filter(Boolean).slice(0, 50).join('\n');
      const title = String(d.title || 'Bài mới').slice(0, 200);
      const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => String(r[0]));
      const at = d.id ? ids.indexOf(String(d.id)) : -1;
      if (at > 0) {
        sh.getRange(at + 1, 2, 1, 2).setValues([[title, sentences]]);
        return json_({ ok: true, id: d.id });
      }
      const id = 'b' + Date.now().toString(36);
      sh.appendRow([id, title, sentences, new Date()]);
      return json_({ ok: true, id });
    }
    if (d.action === 'deleteLesson') {
      const sh = lessonsSheet_();
      const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => String(r[0]));
      const at = ids.indexOf(String(d.id));
      if (at > 0) sh.deleteRow(at + 1);
      return json_({ ok: true });
    }
    return json_({ ok: false, error: 'Không rõ yêu cầu' });
  } finally {
    lock.releaseLock();
  }
}
