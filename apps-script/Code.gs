/**
 * 宿題ノート — Google スプレッドシート側のプログラム（Apps Script）
 *
 * このスプレッドシートが、先生と生徒のデータの置き場所になります。
 * アプリ（index.html）はこのスクリプトを「ウェブアプリ」として公開した URL にだけ話しかけます。
 *
 *   先生 … 先生用キー（このスクリプトのプロパティに保存）で全部を読み書き
 *   生徒 … 生徒ごとの生徒用キーで、自分の分だけ読める・「やった」とメモだけ書ける
 *
 * 使い方は README の「最初の準備」を見てください。
 */

const SHEETS = {
  students: { name: '生徒', cols: [
    ['id', 'ID'], ['name', '名前'], ['grade', '学年'], ['memo', 'メモ（生徒には見えません）'], ['token', '生徒用キー'],
    ['active', '在籍'], ['order', '並び順'],
    ['gDone', '文法：済んだ章'], ['gPri', '文法：優先する章'], ['wDone', '単語：合格済みのページ'], ['pace', '文法：1週の章数'],
    ['wDoneM', '単語：意味の合格済みページ'], ['wDoneK', '単語：書き取りの合格済みページ'], ['updated', '更新']] },
  materials: { name: '教材', cols: [
    ['id', 'ID'], ['name', '教材名'], ['kind', '種類'], ['unit', '単位'], ['total', '全体の数'], ['order', '並び順'],
    ['data', '中身（JSON）'], ['updated', '更新']] },
  homework: { name: '宿題', cols: [
    ['id', 'ID'], ['student', '生徒ID'], ['week', '週（はじめの日）'], ['material', '教材ID'], ['title', '内容'],
    ['part', 'ページ・章'], ['test', 'テストの種類'],
    ['from', '範囲（から）'], ['to', '範囲（まで）'], ['due', '期限'],
    ['done', '生徒：やった'], ['doneAt', 'やった日'], ['note', '生徒のメモ'],
    ['check', '先生：確認'], ['score', '点数'], ['max', '満点'], ['comment', '先生のコメント'], ['updated', '更新']] },
  settings: { name: '設定', cols: [['key', '項目'], ['value', '値']] }
};
// fields a student may change on their own homework
const STUDENT_FIELDS = ['done', 'doneAt', 'note'];
const BOOL_FIELDS = { active: true, done: true };
const NUM_FIELDS = { order: true, total: true, from: true, to: true, score: true, max: true, part: true, pace: true };

/* ---------------- first-time setup ----------------
 * Apps Script の画面で、上の関数の選択が「setup」になっているのを確かめて「実行」を押します。
 * 終わると、下の「実行ログ」に先生用キーが出ます（スプレッドシートの画面にもお知らせが出ます）。
 */
function setup() {
  const ss = SpreadsheetApp.getActive();
  if (!ss) throw new Error('このスクリプトはスプレッドシートにつながっていません。スプレッドシートを開いて、メニューの「拡張機能」→「Apps Script」で開いた画面に貼り付けてください。');
  for (const t of Object.keys(SHEETS)) ensureSheet_(ss, t);
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('TEACHER_KEY')) props.setProperty('TEACHER_KEY', randomKey_(32));
  if (!readRows_('settings').length) {
    writeAll_('settings', [{ key: 'className', value: '' }, { key: 'weekStart', value: '1' }, { key: 'passRate', value: '80' }]);
  }
  const key = props.getProperty('TEACHER_KEY');
  console.log('準備ができました。シート「生徒」「教材」「宿題」「設定」を作りました。');
  console.log('先生用キー： ' + key);
  console.log('このキーをアプリの「先生としてはじめる」に入れてください。生徒には教えないでください。');
  console.log('つぎに、右上の「デプロイ」→「新しいデプロイ」でウェブアプリとして公開します（README の手順 5）。');
  try { ss.toast('準備ができました。先生用キーは Apps Script の「実行ログ」か、メニュー「宿題ノート」→「先生用キーを表示」で見られます。', '宿題ノート', 15); } catch (e) { /* no spreadsheet window */ }
  return key;
}

/* ---------------- menu (appears after reloading the spreadsheet) ---------------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('宿題ノート')
    .addItem('最初の準備（シートを作る）', 'setupFromMenu')
    .addItem('先生用キーを表示', 'showTeacherKey')
    .addItem('先生用キーを作り直す', 'resetTeacherKey')
    .addToUi();
}
function setupFromMenu() { setup(); showTeacherKey(); }
function showTeacherKey() {
  const key = PropertiesService.getScriptProperties().getProperty('TEACHER_KEY');
  const msg = key ? '先生用キー：\n\n' + key + '\n\nアプリの「先生としてはじめる」に入れてください。生徒には教えないでください。' : 'まだ準備ができていません。メニューの「最初の準備」を先に押してください。';
  console.log(msg);
  try { SpreadsheetApp.getUi().alert('宿題ノート', msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) { /* run from the editor: see the 実行ログ */ }
}
function resetTeacherKey() {
  PropertiesService.getScriptProperties().setProperty('TEACHER_KEY', randomKey_(32));
  showTeacherKey();
}

/* ---------------- web app entry points ---------------- */
function doGet(e) {
  // GET is only for checking that the URL works; data goes through POST
  return json_({ ok: true, app: 'shukudai-note', version: 1 });
}
function doPost(e) {
  let req;
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return json_({ ok: false, error: 'bad-request' }); }
  try { return json_(handle_(req)); }
  catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
}

function handle_(req) {
  const a = String(req.a || '');
  if (a === 'ping') return { ok: true, className: setting_('className') };
  if (req.k != null) {
    if (!isTeacher_(req.k)) return { ok: false, error: 'teacher-key' };
    return teacher_(a, req);
  }
  if (req.t != null) {
    const me = readRows_('students').find(s => s.token && s.token === String(req.t));
    if (!me || me.active === false) return { ok: false, error: 'student-key' };
    return student_(a, req, me);
  }
  return { ok: false, error: 'no-key' };
}

/* ---------------- teacher ---------------- */
function teacher_(a, req) {
  if (a === 'load') {
    return { ok: true, students: readRows_('students'), materials: readRows_('materials'), homework: readRows_('homework'), settings: settingsObj_(), now: Date.now() };
  }
  if (a === 'put') return withLock_(() => ({ ok: true, rows: upsert_(req.table, Array.isArray(req.rows) ? req.rows : [req.row]) }));
  if (a === 'del') return withLock_(() => ({ ok: true, n: remove_(req.table, Array.isArray(req.ids) ? req.ids : [req.id]) }));
  if (a === 'newToken') return withLock_(() => ({ ok: true, rows: upsert_('students', [{ id: req.id, token: randomKey_(20) }]) }));
  if (a === 'settings') return withLock_(() => {
    const cur = settingsObj_();
    for (const k in (req.values || {})) cur[k] = String(req.values[k]);
    writeAll_('settings', Object.keys(cur).map(k => ({ key: k, value: cur[k] })));
    return { ok: true, settings: cur };
  });
  return { ok: false, error: 'unknown-action' };
}

/* ---------------- student ---------------- */
function student_(a, req, me) {
  const pub = { id: me.id, name: me.name, grade: me.grade, gDone: me.gDone, gPri: me.gPri, wDone: me.wDone, wDoneM: me.wDoneM, wDoneK: me.wDoneK, pace: me.pace };
  if (a === 'me') {
    return { ok: true, student: pub, materials: readRows_('materials'), homework: readRows_('homework').filter(h => h.student === me.id), settings: { className: setting_('className'), weekStart: setting_('weekStart'), passRate: setting_('passRate') }, now: Date.now() };
  }
  if (a === 'done') return withLock_(() => {
    const hw = readRows_('homework').find(h => h.id === String(req.id));
    if (!hw || hw.student !== me.id) return { ok: false, error: 'not-yours' };
    const patch = { id: hw.id };
    for (const f of STUDENT_FIELDS) if (f in req) patch[f] = req[f];
    if ('done' in req) patch.doneAt = req.done ? today_() : '';
    return { ok: true, rows: upsert_('homework', [patch]) };
  });
  return { ok: false, error: 'unknown-action' };
}

/* ---------------- sheet helpers ---------------- */
function ensureSheet_(ss, table) {
  const def = SHEETS[table];
  let sh = ss.getSheetByName(def.name);
  if (!sh) sh = ss.insertSheet(def.name);
  const header = def.cols.map(c => c[1]);
  const cur = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
  if (!cur.length || cur.every(v => v === '')) {
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else {
    // add any missing columns at the end (keeps columns the teacher added or moved)
    const missing = header.filter(h => cur.indexOf(h) < 0);
    if (missing.length) sh.getRange(1, cur.length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
  }
  sh.getRange(1, 1, sh.getMaxRows(), Math.max(sh.getLastColumn(), header.length)).setNumberFormat('@');  // keep dates and keys as plain text
  return sh;
}
const checked_ = {};
function sheet_(table) {
  const def = SHEETS[table];
  if (!def) throw new Error('unknown-table');
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(def.name);
  // a newer version of this script may know more columns: add them once (also creates a missing sheet)
  if (!sh || !checked_[table]) {
    const head = sh && sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
    if (!sh || def.cols.some(c => head.indexOf(c[1]) < 0)) sh = ensureSheet_(ss, table);
    checked_[table] = true;
  }
  return sh;
}
// header text → column index (0-based), found by the label so the teacher may reorder columns
function colMap_(table, sh) {
  const lastCol = sh.getLastColumn();
  const head = lastCol ? sh.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  const map = {};
  for (const [key, label] of SHEETS[table].cols) { const i = head.indexOf(label); if (i >= 0) map[key] = i; }
  return { map, width: lastCol };
}
function cell_(key, v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  if (BOOL_FIELDS[key]) return v === true || v === 'TRUE' || v === 'true' || v === 1 || v === '1' || (key === 'active' && v === '');
  if (NUM_FIELDS[key]) return v === '' || v == null ? null : (isNaN(+v) ? null : +v);
  return v == null ? '' : String(v);
}
function readRows_(table) {
  const sh = sheet_(table), { map } = colMap_(table, sh);
  const n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  const vals = sh.getRange(2, 1, n, sh.getLastColumn()).getValues();
  const out = [];
  for (const r of vals) {
    const o = {};
    for (const key in map) o[key] = cell_(key, r[map[key]]);
    if (table === 'settings' ? o.key : o.id) out.push(o);
  }
  return out;
}
function toCell_(key, v) {
  if (BOOL_FIELDS[key]) return v ? 'TRUE' : 'FALSE';
  if (v == null) return '';
  return String(v);
}
function upsert_(table, rows) {
  const sh = sheet_(table), { map, width } = colMap_(table, sh);
  const n = Math.max(0, sh.getLastRow() - 1);
  const vals = n ? sh.getRange(2, 1, n, width).getValues() : [];
  const idCol = map.id, byId = {};
  vals.forEach((r, i) => { if (r[idCol] !== '') byId[String(r[idCol])] = i; });
  const keys = SHEETS[table].cols.map(c => c[0]);
  const out = [];
  for (const patch of rows) {
    if (!patch || typeof patch !== 'object') continue;
    let id = patch.id ? String(patch.id) : '';
    let i = id && id in byId ? byId[id] : -1;
    let row;
    if (i < 0) {
      if (!id) id = newId_(table);
      row = new Array(width).fill('');
      row[idCol] = id;
      if (table === 'students') { row[map.token] = randomKey_(20); if ('active' in map) row[map.active] = 'TRUE'; }
      vals.push(row); i = vals.length - 1; byId[id] = i;
    } else row = vals[i];
    for (const k of keys) if (k !== 'id' && k !== 'updated' && k in patch && k in map) {
      if (table === 'students' && k === 'token' && !patch.token) continue;
      row[map[k]] = toCell_(k, patch[k]);
    }
    if ('updated' in map) row[map.updated] = new Date().toISOString();
    const o = { id };
    for (const k in map) o[k] = cell_(k, row[map[k]]);
    out.push(o);
  }
  if (vals.length) sh.getRange(2, 1, vals.length, width).setNumberFormat('@').setValues(vals);
  return out;
}
function remove_(table, ids) {
  const sh = sheet_(table), { map } = colMap_(table, sh);
  const n = sh.getLastRow() - 1;
  if (n <= 0) return 0;
  const want = {}; ids.forEach(x => { want[String(x)] = true; });
  const col = sh.getRange(2, map.id + 1, n, 1).getValues();
  let count = 0;
  for (let i = n - 1; i >= 0; i--) if (want[String(col[i][0])]) { sh.deleteRow(i + 2); count++; }
  // removing a student also removes their homework
  if (table === 'students') {
    const hw = readRows_('homework').filter(h => want[h.student]).map(h => h.id);
    if (hw.length) remove_('homework', hw);
  }
  return count;
}
function writeAll_(table, rows) {
  const sh = sheet_(table), { map, width } = colMap_(table, sh);
  const n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 1, n, width).clearContent();
  if (!rows.length) return;
  const vals = rows.map(o => { const r = new Array(width).fill(''); for (const k in map) if (k in o) r[map[k]] = toCell_(k, o[k]); return r; });
  sh.getRange(2, 1, vals.length, width).setNumberFormat('@').setValues(vals);
}
function settingsObj_() { const o = {}; for (const r of readRows_('settings')) o[r.key] = r.value; return o; }
function setting_(k) { return settingsObj_()[k] || ''; }

/* ---------------- small helpers ---------------- */
function isTeacher_(k) {
  const key = PropertiesService.getScriptProperties().getProperty('TEACHER_KEY');
  return !!key && typeof k === 'string' && k.length === key.length && k === key;
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function randomKey_(n) {
  const abc = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789';
  let s = '';
  while (s.length < n) for (const b of Utilities.getUuid().replace(/-/g, '').match(/../g)) { if (s.length < n) s += abc[parseInt(b, 16) % abc.length]; }
  return s;
}
function newId_(table) { return table.slice(0, 1) + Date.now().toString(36) + randomKey_(4); }
function today_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
