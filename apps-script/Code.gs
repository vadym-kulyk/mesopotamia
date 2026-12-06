/**
 * «Месопотамія» Жадана — таблиця результатів для вчителя і профілі учнів.
 *
 * Учень входить за іменем і PIN із 4 цифр. Його відповіді зберігаються тут (прихований аркуш «_Профілі»),
 * тож на будь-якому пристрої він бачить свої результати. Кожен учень — один рядок у «Результатах».
 * Рядки з однаковим іменем (навіть у різному порядку слів чи з різним регістром) об'єднуються самі.
 * Учнів з різним написанням імені вчитель об'єднує через меню «📚 Месопотамія → Об'єднати двох учнів…».
 *
 * Встановлення: див. README.md (Розширення → Apps Script → вставити цей код → Розгорнути → Керувати розгортаннями → Нова версія).
 */
const STORIES = ['Марат', 'Ромео', 'Іван', 'Маріо', 'Юра', 'Фома', 'Матвій', 'Боб', 'Лука'];
const RES_HEAD = ['ID', 'Оновлено', 'Учень']
  .concat(STORIES.map(s => s + ', %'))
  .concat(['Гра: перша спроба, %', 'Гра: найкраща, %', 'Спроб гри', 'Есе зараховано', 'Відповідей на запитання']);
const ESSAY_HEAD = ['Ключ', 'Оновлено', 'Учень', 'Новела / група', '№', 'Запитання', 'Відповідь', 'Знаків'];
const PROF_HEAD = ['Ключ', 'Учень', 'PIN-хеш', 'Оновлено', 'Стан (службове)'];
const ALIAS_HEAD = ['Приєднаний ключ', 'Основний ключ', 'Коли'];
const CHUNK = 45000;
const CODE_VER = '2026-12-06.2'; // версія коду: міняється з кожним оновленням
const SELF_SRC = 'https://raw.githubusercontent.com/vadym-kulyk/mesopotamia/main/apps-script/Code.gs';
const NUM_FROM = 4; // перший стовпчик із числами в «Результатах» (D)

/* ---------- веб-застосунок ---------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.a === 'names') return json_({ ok: true, names: listNames_() });
    if (p.a === 'login') return json_(withLock_(() => login_(p.name, p.pin)));
    if (p.a === 'state') return json_(getState_(p.key, p.token));
    if (p.a === 'ver') return json_({ ok: true, ver: CODE_VER });
    if (p.a === 'update') return json_(withLock_(() => selfUpdate_()));
    return out('Таблиця «Месопотамія» готова приймати результати.');
  } catch (err) {
    return json_({ ok: false, err: String(err && err.message || err) });
  }
}

function doPost(e) {
  return withLock_(() => {
    const d = JSON.parse(e.postData.contents);
    if (!d || !d.name) return out('no name');
    const now = new Date();
    let key = resolve_(nkey_(d.name));
    let name = safe(d.name).slice(0, 80);
    if (d.token) {
      const pr = profile_(resolve_(String(d.id || '')));
      if (pr && pr.hash && pr.hash === d.token) {
        key = pr.key; name = pr.name;
        if (d.state) writeState_(pr.row, d.state, now);
      }
    }
    if (!key) return out('no name');
    const st = d.stories || [];
    const vals = STORIES.map((s, i) => (st[i] && typeof st[i].pct === 'number') ? st[i].pct : '')
      .concat([num(d.game && d.game.first), num(d.game && d.game.best), num(d.game && d.game.tries), num(d.openDone), num(d.answered)]);
    upsertRes_(key, name, vals, now);
    const es = sheet('Есе', ESSAY_HEAD, false);
    (d.open || []).slice(0, 120).forEach(o => {
      const a = safe(o.a).slice(0, 20000);
      upsertKey_(es, [key + '#' + o.i, now, name, safe(o.g), Number(o.i) + 1, safe(o.q), a, a.length]);
    });
    return out('ok');
  });
}

/* ---------- профілі ---------- */
function login_(rawName, pin) {
  const name = safe(String(rawName || '').trim().replace(/\s+/g, ' ')).slice(0, 60);
  if (name.length < 2) return { ok: false, err: 'name' };
  if (!/^\d{4}$/.test(String(pin || ''))) return { ok: false, err: 'pinfmt' };
  const key = resolve_(nkey_(name));
  if (!key) return { ok: false, err: 'name' };
  const cache = CacheService.getScriptCache(), ck = 'fail:' + key.slice(0, 200);
  if (Number(cache.get(ck) || 0) >= 8) return { ok: false, err: 'wait' };
  const h = hash_(pin);
  let pr = profile_(key);
  if (pr && pr.hash && pr.hash !== h) { cache.put(ck, String(Number(cache.get(ck) || 0) + 1), 600); return { ok: false, err: 'pin' }; }
  const sh = sheet('_Профілі', PROF_HEAD, false);
  const display = resName_(key) || name;
  let isNew = false, firstPin = false;
  if (!pr) { sh.appendRow([key, display, h, new Date()]); pr = profile_(key); isNew = !resName_(key); firstPin = true; }
  else if (!pr.hash) { sh.getRange(pr.row, 3).setValue(h); firstPin = true; }
  return { ok: true, key: key, name: pr.name || display, token: h, state: readState_(pr.row), isNew: isNew, firstPin: firstPin, best: best_(key) };
}

function getState_(key, token) {
  const pr = profile_(resolve_(String(key || '')));
  if (!pr || !pr.hash || pr.hash !== token) return { ok: false, err: 'pin' };
  return { ok: true, key: pr.key, name: pr.name, state: readState_(pr.row), best: best_(pr.key) };
}

function profile_(key) {
  if (!key) return null;
  const sh = sheet('_Профілі', PROF_HEAD, false), n = sh.getLastRow();
  if (n < 2) return null;
  const v = sh.getRange(2, 1, n - 1, 3).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === key) return { row: i + 2, key: key, name: String(v[i][1]), hash: String(v[i][2] || '') };
  return null;
}

function readState_(row) {
  const sh = sheet('_Профілі', PROF_HEAD, false), w = sh.getLastColumn();
  if (w < 5) return null;
  const txt = sh.getRange(row, 5, 1, w - 4).getValues()[0].join('');
  try { return txt ? JSON.parse(txt) : null; } catch (e) { return null; }
}

function writeState_(row, state, now) {
  const sh = sheet('_Профілі', PROF_HEAD, false);
  const keep = { ans: state.ans || {}, open: state.open || {}, game: state.game || {}, att: state.att || {} };
  const txt = JSON.stringify(keep), parts = [];
  for (let i = 0; i < txt.length; i += CHUNK) parts.push(txt.slice(i, i + CHUNK));
  const w = Math.max(sh.getLastColumn() - 4, parts.length);
  if (sh.getMaxColumns() < 4 + w) sh.insertColumnsAfter(sh.getMaxColumns(), 4 + w - sh.getMaxColumns());
  while (parts.length < w) parts.push('');
  sh.getRange(row, 4, 1, 1 + w).setValues([[now].concat(parts)]);
}

// хеш не залежить від імені, щоб після об'єднання учнів PIN лишався чинним
function hash_(pin) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'meso|' + pin, Utilities.Charset.UTF_8)
    .map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}

/* Два стани однієї людини → один: з кожного запитання береться кращий бал, з есе — довший текст. */
function qScore_(a) { return !a ? -1 : (typeof a.sc === 'number' ? a.sc : (a.ok ? 1 : 0)); }
function mergeState_(a, b) {
  a = a || {}; b = b || {};
  const ans = Object.assign({}, b.ans || {});
  Object.keys(a.ans || {}).forEach(k => { if (qScore_(a.ans[k]) >= qScore_(ans[k])) ans[k] = a.ans[k]; });
  const open = Object.assign({}, b.open || {});
  Object.keys(a.open || {}).forEach(k => { if (String(a.open[k] || '').trim().length >= String(open[k] || '').trim().length) open[k] = a.open[k]; });
  const ga = a.game || {}, gb = b.game || {};
  const best = Math.max(isNum(ga.best) ? ga.best : -1, isNum(gb.best) ? gb.best : -1);
  const att = Object.assign({}, b.att || {});
  Object.keys(a.att || {}).forEach(k => { att[k] = Math.max(att[k] || 0, a.att[k] || 0); });
  return { ans: ans, open: open, att: att, game: { first: isNum(ga.first) ? ga.first : (isNum(gb.first) ? gb.first : null), best: best < 0 ? null : best, tries: Math.max(ga.tries || 0, gb.tries || 0) } };
}
function isNum(v) { return typeof v === 'number' && isFinite(v); }

/* ---------- ключ учня: однакові імена → один ключ ---------- */
function nkey_(s) {
  return String(s || '').toLowerCase().replace(/ё/g, 'е').replace(/[’ʼ`ʹ‘]/g, "'")
    .replace(/[^a-zа-яіїєґ' ]/gi, ' ').split(/\s+/).filter(Boolean).sort().join(' ');
}
let ALIAS = null; // читається один раз за виклик
function resolve_(key) {
  if (!key) return key;
  if (!ALIAS) {
    ALIAS = {};
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('_Псевдоніми');
    if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { ALIAS[String(r[0])] = String(r[1]); });
  }
  for (let step = 0; step < 5 && ALIAS[key]; step++) key = ALIAS[key];
  return key;
}

function listNames_() {
  const seen = {}, out = [];
  const add = (key, name) => { if (key && name && !seen[key]) { seen[key] = 1; out.push(name); } };
  const res = sheet('Результати', RES_HEAD, true), n = res.getLastRow();
  if (n > 1) res.getRange(2, 1, n - 1, 3).getValues().forEach(r => add(resolve_(nkey_(r[2])), String(r[2]).trim().replace(/\s+/g, ' ')));
  const pr = sheet('_Профілі', PROF_HEAD, false), m = pr.getLastRow();
  if (m > 1) pr.getRange(2, 1, m - 1, 2).getValues().forEach(r => add(String(r[0]), String(r[1])));
  return out.sort((a, b) => a.localeCompare(b, 'uk'));
}

/** Найкращі відсотки учня за новели з «Результатів» — їх сайт показує учневі. */
function best_(key) {
  const sh = sheet('Результати', RES_HEAD, true), n = sh.getLastRow();
  if (n < 2) return null;
  const v = sh.getRange(2, 1, n - 1, 3 + STORIES.length).getValues();
  let best = null;
  v.forEach(r => {
    if (String(r[0]) !== key && resolve_(nkey_(r[2])) !== key) return;
    const row = r.slice(3).map(x => isNum(x) ? x : 0);
    best = best ? best.map((x, i) => Math.max(x, row[i])) : row;
  });
  return best;
}

function resName_(key) {
  const sh = sheet('Результати', RES_HEAD, true), n = sh.getLastRow();
  if (n < 2) return '';
  const v = sh.getRange(2, 1, n - 1, 3).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === key || resolve_(nkey_(v[i][2])) === key) return String(v[i][2]).trim().replace(/\s+/g, ' ');
  return '';
}

/* ---------- «Результати»: один рядок на учня, числа — найкращі ---------- */
function upsertRes_(key, name, vals, now) {
  const sh = sheet('Результати', RES_HEAD, true), n = sh.getLastRow();
  if (n > 1) {
    const all = sh.getRange(2, 1, n - 1, RES_HEAD.length).getValues();
    const hits = [];
    all.forEach((r, i) => { if (String(r[0]) === key || resolve_(nkey_(r[2])) === key) hits.push(i); });
    if (hits.length) {
      let merged = vals.slice();
      hits.forEach(i => { merged = maxRow_(merged, all[i].slice(NUM_FROM - 1)); });
      const keepName = String(all[hits[0]][2]).trim() || name;
      sh.getRange(hits[0] + 2, 1, 1, RES_HEAD.length).setValues([[key, now, keepName].concat(merged)]);
      hits.slice(1).reverse().forEach(i => sh.deleteRow(i + 2));
      return;
    }
  }
  sh.appendRow([key, now, name].concat(vals));
}
function maxRow_(a, b) {
  return a.map((x, i) => {
    const y = b[i];
    if (!isNum(x)) return isNum(y) ? y : (x === '' ? y : x);
    if (!isNum(y)) return x;
    return i === STORIES.length ? (x || y) : Math.max(x, y); // «перша спроба» гри — перша наявна
  });
}

/* ---------- меню вчителя ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('📚 Месопотамія')
    .addItem('Об\'єднати однакові імена', 'mergeDuplicates')
    .addItem('Об\'єднати двох учнів…', 'mergeTwo')
    .addItem('Скинути PIN учня…', 'resetPin')
    .addSeparator()
    .addItem('Оновити код із GitHub', 'selfUpdate')
    .addToUi();
}

/** Об'єднує рядки з тим самим іменем (регістр, пробіли, порядок слів не важливі). */
function mergeDuplicates() {
  const n = withLock_(() => mergeDuplicates_());
  try { SpreadsheetApp.getUi().alert('Готово. Об\'єднано рядків: ' + n + '.'); } catch (e) {}
}
function mergeDuplicates_() {
  const sh = sheet('Результати', RES_HEAD, true), n = sh.getLastRow();
  if (n < 2) return 0;
  const rows = sh.getRange(2, 1, n - 1, RES_HEAD.length).getValues();
  const groups = {}, order = [];
  rows.forEach(r => {
    const key = resolve_(nkey_(r[2])) || String(r[0]);
    if (!groups[key]) { groups[key] = { key: key, name: String(r[2]).trim().replace(/\s+/g, ' '), t: r[1], nums: r.slice(NUM_FROM - 1) }; order.push(key); return; }
    const g = groups[key];
    g.nums = maxRow_(g.nums, r.slice(NUM_FROM - 1));
    if (r[1] > g.t) g.t = r[1];
  });
  const outRows = order.map(k => [k, groups[k].t, groups[k].name].concat(groups[k].nums));
  sh.getRange(2, 1, n - 1, RES_HEAD.length).clearContent();
  sh.getRange(2, 1, outRows.length, RES_HEAD.length).setValues(outRows);
  if (n - 1 > outRows.length) sh.deleteRows(outRows.length + 2, n - 1 - outRows.length);
  rekeyEssays_(null, null);
  return rows.length - outRows.length;
}

/** Есе: ключ «учень#№» за іменем; з повторів лишається довша відповідь. */
function rekeyEssays_(fromKey, toKey) {
  const es = sheet('Есе', ESSAY_HEAD, false), n = es.getLastRow();
  if (n < 2) return;
  const rows = es.getRange(2, 1, n - 1, ESSAY_HEAD.length).getValues();
  const best = {}, order = [];
  rows.forEach(r => {
    let key = resolve_(nkey_(r[2]));
    if (fromKey && key === fromKey) key = toKey;
    const k = key + '#' + (Number(r[4]) - 1);
    r[0] = k;
    if (!best[k]) { best[k] = r; order.push(k); }
    else if (String(r[6]).length > String(best[k][6]).length) best[k] = r;
  });
  const outRows = order.map(k => best[k]);
  es.getRange(2, 1, n - 1, ESSAY_HEAD.length).clearContent();
  es.getRange(2, 1, outRows.length, ESSAY_HEAD.length).setValues(outRows);
  if (n - 1 > outRows.length) es.deleteRows(outRows.length + 2, n - 1 - outRows.length);
}

/** Об'єднує учня з іншим написанням імені (напр., «Граюовський» → «Грабовський»). */
function mergeTwo() {
  const ui = SpreadsheetApp.getUi();
  const a = ui.prompt('Об\'єднати двох учнів (1/2)', 'Ім\'я, яке ЗАЛИШИТИ (як у стовпчику «Учень»):', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  const b = ui.prompt('Об\'єднати двох учнів (2/2)', 'Ім\'я, яке ПРИЄДНАТИ до «' + a.getResponseText().trim() + '»:', ui.ButtonSet.OK_CANCEL);
  if (b.getSelectedButton() !== ui.Button.OK) return;
  const msg = withLock_(() => mergeTwo_(a.getResponseText(), b.getResponseText()));
  ui.alert(msg);
}
function mergeTwo_(keepName, joinName) {
  const kA = resolve_(nkey_(keepName)), kB = resolve_(nkey_(joinName));
  if (!kA || !kB) return 'Порожнє ім\'я.';
  if (kA === kB) return 'Це вже одна людина.';
  // псевдонім: усе, що надсилається під іменем B, тепер іде до A
  const al = sheet('_Псевдоніми', ALIAS_HEAD, false);
  al.appendRow([kB, kA, new Date()]);
  ALIAS = null;
  // профілі: відповіді B додаються до A
  const pA = profile_(kA), pB = profile_(kB), pr = sheet('_Профілі', PROF_HEAD, false);
  if (pB) {
    const merged = mergeState_(pA ? readState_(pA.row) : null, readState_(pB.row));
    if (pA) writeState_(pA.row, merged, new Date());
    else { pr.getRange(pB.row, 1, 1, 2).setValues([[kA, resName_(kA) || keepName.trim()]]); }
    if (pA) pr.deleteRow(pB.row);
  }
  // таблиця й есе
  mergeDuplicates_();
  rekeyEssays_(kB, kA);
  return 'Готово: «' + joinName.trim() + '» приєднано до «' + keepName.trim() + '». Учень входить під іменем «' + keepName.trim() + '»' +
    (pA ? ' зі своїм PIN.' : (pB ? ' з PIN, який він придумав для «' + joinName.trim() + '».' : '. PIN він придумає під час першого входу.'));
}

function resetPin() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Скинути PIN', 'Ім\'я учня (як у стовпчику «Учень»):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const p = profile_(resolve_(nkey_(r.getResponseText())));
  if (!p) return ui.alert('Такого профілю немає. Учень ще жодного разу не входив із PIN — він придумає його під час першого входу.');
  sheet('_Профілі', PROF_HEAD, false).getRange(p.row, 3).setValue('');
  ui.alert('PIN скинуто. Під час наступного входу учень придумає новий PIN, а його результати збережуться.');
}

/* ---------- допоміжне ---------- */
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function out(t) { return ContentService.createTextOutput(t); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function num(v) { return typeof v === 'number' && isFinite(v) ? v : ''; }
// захист від формул у тексті учня
function safe(v) { const s = String(v == null ? '' : v); return /^[=+\-@]/.test(s) ? "'" + s : s; }

function sheet(name, head, isRes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#99cc00').setWrap(true);
    sh.setFrozenRows(1);
    if (name.charAt(0) === '_') { sh.hideSheet(); return sh; }
    sh.hideColumns(1);
    sh.getRange('B:B').setNumberFormat('dd.MM.yyyy HH:mm');
    if (isRes) {
      sh.setFrozenColumns(3);
      sh.setColumnWidth(3, 200);
      const pct = sh.getRange(2, 4, 1000, STORIES.length + 2);
      sh.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
        .setGradientMinpointWithValue('#f4c7c3', SpreadsheetApp.InterpolationType.NUMBER, '0')
        .setGradientMidpointWithValue('#fce8b2', SpreadsheetApp.InterpolationType.NUMBER, '60')
        .setGradientMaxpointWithValue('#b7e1a1', SpreadsheetApp.InterpolationType.NUMBER, '100')
        .setRanges([pct]).build()]);
    } else {
      sh.setColumnWidth(6, 320); sh.setColumnWidth(7, 480);
      sh.getRange('F:G').setWrap(true);
    }
    const first = ss.getSheetByName('Аркуш1') || ss.getSheetByName('Sheet1');
    if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  }
  return sh;
}

function upsertKey_(sh, row) {
  const n = sh.getLastRow();
  if (n > 1) {
    const keys = sh.getRange(2, 1, n - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]) === String(row[0])) { sh.getRange(i + 2, 1, 1, row.length).setValues([row]); return; }
    }
  }
  sh.appendRow(row);
}

/** Запусти один раз вручну (▶ Виконати): створює аркуші й одразу об'єднує однакові імена. */
function setup() {
  sheet('Результати', RES_HEAD, true);
  sheet('Есе', ESSAY_HEAD, false);
  sheet('_Профілі', PROF_HEAD, false);
  withLock_(() => mergeDuplicates_());
}

/* ---------- самооновлення з GitHub ----------
 * Бере Code.gs з гілки main репозиторію сайту, записує його в цей проєкт, створює нову версію
 * й переводить на неї веб-застосунок (адреса /exec та сама). Викликається адресою …/exec?a=update
 * або з меню «📚 Месопотамія → Оновити код із GitHub». Потрібен увімкнений Apps Script API:
 * https://script.google.com/home/usersettings. Код береться лише з цього репозиторію. */
function selfUpdate() {
  const r = selfUpdate_();
  const msg = r.changed ? 'Код оновлено до версії ' + r.ver + '.' : 'Код уже найновіший (' + CODE_VER + ').';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
  return msg;
}
function selfUpdate_() {
  const cache = CacheService.getScriptCache();
  if (cache.get('selfUpdate')) return { ok: false, err: 'wait' };
  cache.put('selfUpdate', '1', 60);
  const id = ScriptApp.getScriptId(), base = 'https://script.googleapis.com/v1/projects/' + id;
  const call = (method, path, body) => {
    const o = { method: method, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true };
    if (body) { o.contentType = 'application/json'; o.payload = JSON.stringify(body); }
    const res = UrlFetchApp.fetch(base + path, o), j = JSON.parse(res.getContentText() || '{}');
    if (res.getResponseCode() >= 300) throw new Error('Apps Script API ' + res.getResponseCode() + ': ' + ((j.error && j.error.message) || ''));
    return j;
  };
  const src = UrlFetchApp.fetch(SELF_SRC + '?t=' + Date.now()).getContentText();
  const ver = (/const CODE_VER = '([^']+)'/.exec(src) || [])[1];
  if (!ver || src.indexOf('function doPost') < 0) throw new Error('GitHub повернув не той файл');
  const files = call('get', '/content').files.map(f => ({ name: f.name, type: f.type, source: f.source }));
  const js = files.filter(f => f.type === 'SERVER_JS'), code = js.length === 1 ? js[0] : js.filter(f => f.name === 'Code')[0];
  if (!code) throw new Error('Не знайшов файл коду в проєкті');
  if (code.source === src) return { ok: true, changed: false, ver: CODE_VER };
  code.source = src;
  call('put', '/content', { files: files });
  const v = call('post', '/versions', { description: 'GitHub ' + ver });
  const deps = (call('get', '/deployments').deployments || []).filter(d =>
    d.deploymentConfig && d.deploymentConfig.versionNumber && (d.entryPoints || []).some(e => e.entryPointType === 'WEB_APP'));
  deps.forEach(d => call('put', '/deployments/' + d.deploymentId, { deploymentConfig: {
    scriptId: id, versionNumber: v.versionNumber, manifestFileName: 'appsscript', description: 'GitHub ' + ver } }));
  return { ok: true, changed: true, ver: ver, version: v.versionNumber, deployments: deps.length };
}
