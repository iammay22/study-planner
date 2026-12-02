/**
 * 期末讀書進度表：試算表後端
 * 作者：may22
 *
 * 誰會來找這支程式：
 * 1. iPhone 捷徑：先拿「要在手機上完成／新增的事」，再把行事曆和提醒事項送上來
 * 2. 讀書進度表網頁：讀資料、勾完成、新增待辦、改重要程度
 *
 * 第一次用：在下面 SECRET 填一組自己的密碼，執行 setup() 一次，再部署成網頁應用程式。
 */

const SECRET = '在這裡換成你自己的密碼';

const TABS = {
  events:    ['標題', '開始', '結束', '行事曆', '整天'],
  reminders: ['標題', '截止', '清單', '完成', 'key'],
  meta:      ['key', '重要', '緊急', '更新時間'],
  queue:     ['id', '動作', 'key', '標題', '截止', '狀態', '建立時間']
};

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(TABS).forEach(name => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  let info = ss.getSheetByName('說明') || ss.insertSheet('說明', 0);
  info.clear();
  info.getRange(1, 1, 7, 2).setValues([
    ['分頁', '用途'],
    ['events', '手機行事曆接下來 30 天的行程，每次捷徑同步時整個覆蓋'],
    ['reminders', '手機提醒事項：還沒完成的，加上最近 30 天完成的。每次同步整個覆蓋'],
    ['meta', '網頁上設定的「重要／緊急」，key 是「標題|日期」'],
    ['queue', '網頁上勾完成、新增的事，等捷徑帶回手機。狀態：pending 等手機拿、sent 手機拿走了'],
    ['最後同步', ''],
    ['', '不要手動改 events 和 reminders，下次同步會被蓋掉']
  ]);
  info.getRange('A1:B1').setFontWeight('bold');
}

/* ---------- 共用 ---------- */
function sheet_(name) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }
function rows_(name) {
  const sh = sheet_(name);
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, TABS[name].length).getValues() : [];
}
function replace_(name, data) {
  const sh = sheet_(name);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, TABS[name].length).clearContent();
  if (data.length) sh.getRange(2, 1, data.length, TABS[name].length).setValues(data);
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function text_(s) { return ContentService.createTextOutput(s); }
function str_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Taipei', "yyyy-MM-dd'T'HH:mm");
  return String(v == null ? '' : v);
}
// 捷徑送來的日期可能是「2026-12-02T20:40」或空白，統一成這個格式
function normDate_(s) {
  s = String(s || '').trim();
  const m = s.match(/(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})(?:[ T](\d{1,2}):(\d{2}))?/);
  if (!m) return '';
  const p = x => ('0' + x).slice(-2);
  // 00:00 當成沒有設時間（捷徑格式化沒有時間的日期會變成 00:00）
  const t = m[4] && !(+m[4] === 0 && +m[5] === 0) ? 'T' + p(m[4]) + ':' + m[5] : '';
  return m[1] + '-' + p(m[2]) + '-' + p(m[3]) + t;
}
function keyOf_(title, due) { return String(title).trim() + '|' + String(due).slice(0, 10); }
function lines_(s) {
  return String(s || '').split(/\r?\n/).map(l => l.split(/\t|｜/)).filter(c => c[0] && c[0].trim());
}

/* ---------- GET ---------- */
function doGet(e) {
  const p = e.parameter || {};
  if (p.key !== SECRET) return json_({ ok: false, error: 'key' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (p.action === 'complete') return json_(takeQueue_(['DONE', 'UNDONE']));
    if (p.action === 'add') return json_(takeQueue_(['ADD']));
    return json_(data_());
  } finally { lock.releaseLock(); }
}

// 把等待中的動作交給捷徑，回傳 JSON 陣列，捷徑用「取得字典值」拿 title、due、done
function takeQueue_(types) {
  const sh = sheet_('queue');
  const rows = rows_('queue');
  const out = [];
  rows.forEach((r, i) => {
    if (r[5] === 'pending' && types.indexOf(r[1]) >= 0) {
      const due = str_(r[4]);
      out.push({ title: str_(r[3]), due: due ? due.replace('T', ' ') : '', done: r[1] === 'DONE' ? '1' : '0' });
      sh.getRange(i + 2, 6).setValue('sent');
    }
  });
  return out;
}

function data_() {
  const queue = rows_('queue');
  const meta = {};
  rows_('meta').forEach(r => { meta[r[0]] = { imp: r[1], urg: r[2] }; });
  const reminders = rows_('reminders').map(r => ({
    title: str_(r[0]), due: str_(r[1]), list: str_(r[2]), done: r[3] === true || r[3] === 1 || r[3] === '1', key: str_(r[4])
  }));
  // 網頁上勾了、手機還沒跟上的，先照網頁的狀態顯示
  queue.forEach(q => {
    const r = reminders.find(x => x.key === q[2]);
    if (q[1] === 'DONE' && r) r.done = true;
    if (q[1] === 'UNDONE' && r) r.done = false;
    if (q[1] === 'ADD' && !r) reminders.push({ title: str_(q[3]), due: str_(q[4]), list: '', done: false, key: q[2], pending: true });
  });
  return {
    ok: true,
    syncedAt: PropertiesService.getScriptProperties().getProperty('syncedAt') || '',
    events: rows_('events').map(r => ({ title: str_(r[0]), start: str_(r[1]), end: str_(r[2]), calendar: str_(r[3]), allDay: r[4] === 1 || r[4] === '1' || r[4] === true })),
    reminders: reminders,
    meta: meta
  };
}

/* ---------- POST ---------- */
function doPost(e) {
  const p = e.parameter || {};
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) {}
  const key = p.key || body.key;
  if (key !== SECRET) return json_({ ok: false, error: 'key' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (p.events !== undefined || p.reminders !== undefined) return syncFromPhone_(p);
    if (body.action === 'toggle') return toggle_(body);
    if (body.action === 'add') return add_(body);
    if (body.action === 'meta') return setMeta_(body);
    return json_({ ok: false, error: 'action' });
  } finally { lock.releaseLock(); }
}

// 捷徑送上來的資料，每行用全形直線「｜」分欄（tab 也可以）
// events：標題、開始、結束、行事曆、整天(1/0)
// reminders：標題、截止、清單、完成(1/0)
function syncFromPhone_(p) {
  const events = lines_(p.events).map(c => [c[0].trim(), normDate_(c[1]), normDate_(c[2]), (c[3] || '').trim(), c[4] === '1' || /是|yes|true/i.test(c[4] || '') ? 1 : 0]);
  const seen = {};
  const rems = [];
  lines_(p.reminders).forEach(c => {
    const due = normDate_(c[1]);
    const k = keyOf_(c[0], due);
    const done = c[3] === '1' || /是|yes|true/i.test(c[3] || '') ? 1 : 0;
    if (seen[k] !== undefined) { if (done) rems[seen[k]][3] = 1; return; }
    seen[k] = rems.length;
    rems.push([c[0].trim(), due, (c[2] || '').trim(), done, k]);
  });
  replace_('events', events);
  replace_('reminders', rems);

  // 手機已經處理掉的動作，從 queue 清掉
  const sh = sheet_('queue');
  const keep = rows_('queue').filter(q => {
    if (q[5] !== 'sent') return true;
    const r = rems.find(x => x[4] === q[2]);
    if (q[1] === 'ADD') return !r;
    if (q[1] === 'DONE') return r ? !r[3] : false;
    if (q[1] === 'UNDONE') return r ? !!r[3] : false;
    return false;
  });
  replace_('queue', keep);

  const now = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm');
  PropertiesService.getScriptProperties().setProperty('syncedAt', now);
  const info = sheet_('說明');
  if (info) info.getRange('B6').setValue(now);
  return text_('同步好了：' + events.length + ' 個行程、' + rems.length + ' 個提醒事項');
}

function queuePush_(type, k, title, due) {
  // 同一件事反覆勾，只留最後一次
  const sh = sheet_('queue');
  const keep = rows_('queue').filter(q => !(q[2] === k && q[5] === 'pending' && (q[1] === 'DONE' || q[1] === 'UNDONE')));
  keep.push([Utilities.getUuid(), type, k, title, due, 'pending', new Date()]);
  replace_('queue', keep);
}

function toggle_(b) {
  const r = rows_('reminders').find(x => x[4] === b.k);
  const title = r ? r[0] : b.title;
  const due = r ? str_(r[1]) : (b.due || '');
  // 還沒同步到手機的新增項目，直接改 queue 就好
  const q = rows_('queue').find(x => x[2] === b.k && x[1] === 'ADD' && x[5] === 'pending');
  if (q && b.done) {
    replace_('queue', rows_('queue').filter(x => x[0] !== q[0]));
    return json_({ ok: true, note: 'removed-pending-add' });
  }
  queuePush_(b.done ? 'DONE' : 'UNDONE', b.k, title, due);
  return json_({ ok: true });
}

function add_(b) {
  const title = String(b.title || '').trim();
  if (!title) return json_({ ok: false, error: 'title' });
  const due = normDate_(b.due);
  const k = keyOf_(title, due);
  queuePush_('ADD', k, title, due);
  if (b.imp !== undefined) setMeta_({ k: k, imp: b.imp, urg: 'auto' });
  return json_({ ok: true, k: k });
}

function setMeta_(b) {
  const rows = rows_('meta').filter(r => r[0] !== b.k);
  rows.push([b.k, b.imp ? 1 : 0, b.urg || 'auto', new Date()]);
  replace_('meta', rows);
  return json_({ ok: true });
}
