/**
 * Трекер занять — бекенд у Google-таблиці.
 * 1) Розширення → Apps Script → вставити цей файл → запустити setup()
 * 2) Розгорнути → Нове розгортання → Вебзастосунок (Виконувати від: Я, Доступ: Усі)
 * Секрети (TOKEN, тема ntfy) зберігаються у Script Properties, не в коді.
 */
const TZ = 'Europe/Kiev';
const SHEETS = { students: 'Учні', lessons: 'Заняття' };
const SENT = '_sent';
const FIELDS = {
  students: ['id', 'name', 'price', 'color', 'dur', 'slots', 'active', 'note', 'updatedAt', 'deleted', 'srv'],
  lessons: ['id', 'studentId', 'date', 'time', 'dur', 'status', 'pay', 'price', 'note', 'movedFrom', 'movedTo', 'skip', 'updatedAt', 'deleted', 'srv']
};

/* ===== одноразове налаштування ===== */
function setup() {
  Object.keys(SHEETS).forEach(sheet_);
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(SENT)) ss.insertSheet(SENT).hideSheet();
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('TOKEN')) p.setProperty('TOKEN', rnd_(32));
  if (!p.getProperty('NTFY_TOPIC')) p.setProperty('NTFY_TOPIC', 'tutor-' + rnd_(20));
  if (!p.getProperty('NTFY_SERVER')) p.setProperty('NTFY_SERVER', 'https://ntfy.sh');
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'tick')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(5).create();
  showSettings();
}

/** Показати токен і тему ntfy в журналі виконання */
function showSettings() {
  const p = PropertiesService.getScriptProperties();
  console.log('TOKEN (вставити в застосунок): ' + p.getProperty('TOKEN'));
  console.log('Тема ntfy: ' + p.getProperty('NTFY_TOPIC'));
}
/** Якщо токен «засвітився» — запусти, і встав новий у застосунок */
function newToken() { PropertiesService.getScriptProperties().setProperty('TOKEN', rnd_(32)); showSettings(); }
/** Нова тема ntfy (потім перепідпишись у застосунку ntfy) */
function newTopic() { PropertiesService.getScriptProperties().setProperty('NTFY_TOPIC', 'tutor-' + rnd_(20)); showSettings(); }
/** Перевірка: надіслати тестове сповіщення */
function testPush() { push_(PropertiesService.getScriptProperties(), { title: '✅ Тест', message: 'Сповіщення працюють' }); }

/* ===== веб-API ===== */
function doGet() { return ContentService.createTextOutput('OK'); }

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, err: 'bad json' }); }
  const p = PropertiesService.getScriptProperties();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return out_({ ok: false, err: 'busy' });
  try {
    if (req.a === 'mark') return out_(mark_(req, p));
    if (!p.getProperty('TOKEN') || req.token !== p.getProperty('TOKEN')) return out_({ ok: false, err: 'auth' });
    if (req.a === 'sync') return out_(sync_(req, p));
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, err: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function sync_(req, p) {
  const now = Date.now();
  const since = Number(req.since) || 0;
  const res = { ok: true, now: now };
  ['students', 'lessons'].forEach(kind => {
    const t = table_(kind);
    const changes = (req.changes && req.changes[kind]) || [];
    const pos = {};
    t.rows.forEach((r, i) => { const id = r[t.idx.id]; if (id) pos[id] = i; });
    const back = [];
    let changed = false;
    changes.forEach(c => {
      if (!c || !c.id) return;
      const i = pos[c.id];
      if (i != null && Number(t.rows[i][t.idx.updatedAt]) > Number(c.updatedAt)) { back.push(obj_(t, t.rows[i])); return; }
      const row = t.head.map(h => h === 'srv' ? String(now) : (c[h] == null ? '' : String(c[h])));
      if (i != null) t.rows[i] = row; else { pos[c.id] = t.rows.length; t.rows.push(row); }
      changed = true;
    });
    if (changed) write_(t);
    t.rows.forEach(r => { if (r[t.idx.id] && Number(r[t.idx.srv]) > since) back.push(obj_(t, r)); });
    res[kind] = back;
  });
  const c = req.cfg || {};
  const map = { APP_URL: c.appUrl, SCRIPT_URL: c.scriptUrl, PRE_MIN: c.preMin, END_DELAY: c.endDelay, DIGEST_HOUR: c.digest };
  Object.keys(map).forEach(k => { if (map[k] != null && String(map[k]) !== p.getProperty(k)) p.setProperty(k, String(map[k])); });
  res.ntfy = { server: p.getProperty('NTFY_SERVER'), topic: p.getProperty('NTFY_TOPIC') };
  return res;
}

/** Кнопки з push-сповіщення: позначити заняття без відкриття застосунку */
function mark_(req, p) {
  const token = p.getProperty('TOKEN');
  if (!req.id || !token || req.sig !== sig_(req.id, token)) return { ok: false, err: 'auth' };
  const t = table_('lessons');
  const i = t.rows.findIndex(r => r[t.idx.id] === req.id);
  if (i < 0) return { ok: false, err: 'not found' };
  const r = t.rows[i], now = String(Date.now());
  r[t.idx.status] = req.st === 'cancel' ? 'cancelled' : 'done';
  r[t.idx.pay] = req.st === 'cash' ? 'cash' : req.st === 'fop' ? 'fop' : '';
  r[t.idx.updatedAt] = now;
  r[t.idx.srv] = now;
  write_(t);
  return { ok: true };
}

/* ===== нагадування (тригер кожні 5 хв) ===== */
function tick() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('NTFY_TOPIC')) return;
  const preMin = Number(p.getProperty('PRE_MIN') || 0);
  const endDelay = Number(p.getProperty('END_DELAY') || 0);
  const dRaw = p.getProperty('DIGEST_HOUR');
  const digest = dRaw === null ? 21 : Number(dRaw);
  const appUrl = p.getProperty('APP_URL') || '';
  const scriptUrl = p.getProperty('SCRIPT_URL') || '';
  const token = p.getProperty('TOKEN');

  const st = table_('students');
  const names = {};
  st.rows.forEach(r => { names[r[st.idx.id]] = r[st.idx.name]; });
  const lt = table_('lessons');
  const now = Date.now(), H = 3600e3;
  const sent = sent_();
  let over = 0;

  lt.rows.forEach(r => {
    const l = obj_(lt, r);
    if (!l.id || l.deleted === '1' || l.status !== 'planned' || l.pay) return;
    if (!/^\d{4}-\d\d-\d\d$/.test(l.date) || !/^\d\d:\d\d$/.test(l.time)) return;
    const start = Utilities.parseDate(l.date + ' ' + l.time, TZ, 'yyyy-MM-dd HH:mm').getTime();
    const end = start + (Number(l.dur) || 60) * 60e3;
    const name = names[l.studentId] || 'Заняття';
    const key = l.id + '@' + l.date + l.time;
    const click = appUrl ? appUrl + '#lesson=' + encodeURIComponent(l.id) : undefined;

    if (preMin > 0 && now >= start - preMin * 60e3 && now < start && !sent.has('pre:' + key)) {
      push_(p, { title: '⏰ ' + name + ' · ' + l.time, message: 'Через ' + Math.max(1, Math.round((start - now) / 60e3)) + ' хв', click: click });
      sent.add('pre:' + key);
    }
    if (now >= end + endDelay * 60e3 && now < end + 12 * H && !sent.has('end:' + key)) {
      const act = (label, s) => ({
        action: 'http', label: label, url: scriptUrl, method: 'POST', clear: true,
        body: JSON.stringify({ a: 'mark', id: l.id, st: s, sig: sig_(l.id, token) })
      });
      const msg = { title: name + ' · ' + l.time, message: 'Заняття пройшло? Познач оплату', priority: 4, click: click };
      if (scriptUrl) msg.actions = [act('💵 Готівка', 'cash'), act('🏦 ФОП', 'fop'), act('⏳ Борг', 'debt')];
      push_(p, msg);
      sent.add('end:' + key);
    }
    if (end < now && end > now - 30 * 24 * H) over++;
  });

  if (digest >= 0 && over > 0) {
    const d = new Date();
    const hour = Number(Utilities.formatDate(d, TZ, 'H'));
    const day = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
    if (hour === digest && !sent.has('dig:' + day)) {
      push_(p, { title: '📋 Не позначено: ' + over, message: 'Відкрий застосунок і познач заняття', click: appUrl || undefined });
      sent.add('dig:' + day);
    }
  }
  sent.flush();
}

/* ===== службові ===== */
function push_(p, msg) {
  msg.topic = p.getProperty('NTFY_TOPIC');
  UrlFetchApp.fetch(p.getProperty('NTFY_SERVER') || 'https://ntfy.sh', {
    method: 'post', contentType: 'application/json; charset=utf-8',
    payload: JSON.stringify(msg), muteHttpExceptions: true
  });
}

function sheet_(kind) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEETS[kind]) || ss.insertSheet(SHEETS[kind]);
  const lc = sh.getLastColumn();
  const head = lc ? sh.getRange(1, 1, 1, lc).getDisplayValues()[0] : [];
  const missing = FIELDS[kind].filter(f => head.indexOf(f) < 0);
  if (missing.length) {
    let start = head.length;
    while (start > 0 && !head[start - 1]) start--;
    sh.getRange(1, start + 1, 1, missing.length).setNumberFormat('@').setValues([missing]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function table_(kind) {
  const sh = sheet_(kind);
  const vals = sh.getDataRange().getDisplayValues();
  const head = vals[0];
  const idx = {};
  head.forEach((h, i) => { if (h) idx[h] = i; });
  return { sh: sh, head: head, idx: idx, rows: vals.slice(1) };
}

function obj_(t, r) { const o = {}; t.head.forEach((h, i) => { if (h) o[h] = r[i]; }); return o; }

function write_(t) {
  const all = [t.head].concat(t.rows);
  t.sh.getRange(1, 1, all.length, t.head.length).setNumberFormat('@').setValues(all);
}

function sent_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SENT) || ss.insertSheet(SENT);
  const n = sh.getLastRow();
  const vals = n ? sh.getRange(1, 1, n, 2).getDisplayValues() : [];
  const set = new Set(vals.map(v => v[0]));
  const add = [];
  return {
    has: k => set.has(k),
    add: k => { if (!set.has(k)) { set.add(k); add.push([k, String(Date.now())]); } },
    flush: () => {
      if (!add.length) return;
      if (vals.length > 3000) {
        const cut = Date.now() - 40 * 864e5;
        const rows = vals.filter(r => Number(r[1]) > cut).concat(add);
        sh.clearContents();
        sh.getRange(1, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
      } else {
        sh.getRange(n + 1, 1, add.length, 2).setNumberFormat('@').setValues(add);
      }
    }
  };
}

function sig_(id, token) {
  return Utilities.computeHmacSha256Signature(id, token)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('').slice(0, 24);
}
function rnd_(n) { let s = ''; while (s.length < n) s += Utilities.getUuid().replace(/-/g, ''); return s.slice(0, n); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
