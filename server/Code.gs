/**
 * Ізденіс 209 — сервер бөлігі (Google Apps Script + Google Sheets)
 *
 * ОРНАТУ (бір рет):
 * 1. Google Drive-та жаңа Google кесте ашыңыз (атауы: «Ізденіс 209 — деректер»).
 * 2. Кестеде: Кеңейтімдер (Расширения) → Apps Script.
 * 3. Ашылған редактордағы бар кодты өшіріп, осы файлдың бүкіл мәтінін қойыңыз.
 * 4. Төмендегі ADMIN_PASSWORD мәнін өз құпия сөзіңізге ауыстырыңыз.
 * 5. Жоғарыдағы тізімнен setup функциясын таңдап, «Выполнить» басыңыз (рұқсат сұрағанда келісіңіз).
 * 6. «Начать развертывание» → «Новое развертывание» → түрі: «Веб-приложение»;
 *    «Выполнять от имени»: Я (Мен); «У кого есть доступ»: Все (Барлығы) → «Развернуть».
 * 7. Берілген сілтемені (…/exec) сайттағы config.js файлына қойыңыз.
 */

const ADMIN_PASSWORD = 'ӨЗГЕРТІҢІЗ-209'; // ← setup() алдында өз құпия сөзіңізді жазыңыз

const SHEETS = {
  apps:  ['Нөмір', 'Код', 'Уақыты', 'Конкурс', 'Сынып', 'Оқушы', 'Тең автор', 'Бағыт', 'Секция', 'Тақырып', 'Жетекші', 'Телефон', 'Дайындық', 'Аннотация', 'Мәртебе'],
  evals: ['ID', 'Уақыты', 'Тәлімгер', 'Кезең', 'Сабаққа қатысу', 'К1', 'К2', 'К3', 'К4', 'К5', 'К6', 'К7', 'К8', 'Орташа', 'Пікір', 'Автор'],
  qs:    ['ID', 'Уақыты', 'Түрі', 'Тақырып', 'Мәтін', 'Аты/байланыс', 'Жауап', 'Жарияланды', 'Орындалды'],
  dl:    ['ID', 'Іс-шара', 'Күні'],
  md:    ['Тәлімгер', 'Құжаттар']
};
const NAMES = { apps: 'Өтінімдер', evals: 'Тәлімгерді бағалау', qs: 'Сұрақтар', dl: 'Мерзімдер', md: 'Тәлімгер құжаттары' };
const STATUSES = ['Қабылданды', 'Қаралуда', 'Пысықтау керек', 'Мектеп кезеңінде', 'Ауданға жіберілді', 'Қалаға жіберілді', 'Республикаға жіберілді', 'Қабылданбады'];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(k => {
    let sh = ss.getSheetByName(NAMES[k]);
    if (!sh) sh = ss.insertSheet(NAMES[k]);
    if (sh.getLastRow() === 0) { sh.appendRow(SHEETS[k]); sh.setFrozenRows(1); sh.getRange(1, 1, 1, SHEETS[k].length).setFontWeight('bold'); }
  });
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Лист1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  const p = PropertiesService.getScriptProperties();
  p.setProperty('ADMIN_PASSWORD', ADMIN_PASSWORD);
  if (!p.getProperty('SECRET')) p.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  Logger.log('Дайын. Енді веб-қосымша ретінде орналастырыңыз.');
}

/* ---------- көмекшілер ---------- */
const sheet = k => SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NAMES[k]);
const rows = k => { const sh = sheet(k); const n = sh.getLastRow(); return n < 2 ? [] : sh.getRange(2, 1, n - 1, SHEETS[k].length).getValues(); };
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const clip = (v, n) => String(v == null ? '' : v).trim().slice(0, n);
const now = () => Utilities.formatDate(new Date(), 'Asia/Almaty', 'yyyy-MM-dd HH:mm');
const nowId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
// Кестеге формула ретінде түсіп кетпеуі үшін
const safe = v => /^[=+\-@]/.test(v) ? "'" + v : v;

function tooMany() {
  const c = CacheService.getScriptCache(); const k = 'w' + Math.floor(Date.now() / 60000);
  const n = Number(c.get(k) || 0) + 1; c.put(k, String(n), 120); return n > 60;
}
function sign(exp) {
  const s = PropertiesService.getScriptProperties().getProperty('SECRET');
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(String(exp), s));
}
function tokenOk(t) {
  const [exp, sig] = String(t || '').split('.');
  return exp && sig && Number(exp) > Date.now() && sig === sign(exp);
}

/* ---------- ашық деректер ---------- */
function doGet(e) {
  const a = (e && e.parameter && e.parameter.a) || 'public';
  if (a === 'public') {
    const dl = rows('dl').map(r => ({ id: String(r[0]), t: String(r[1]), d: fmtDate(r[2]) })).filter(x => x.d);
    const qa = rows('qs').filter(r => r[2] === 'att' && r[7] === true && r[6]).map(r => ({ q: String(r[4]), a: String(r[6]) }));
    return out({ ok: true, dl, qa, apps: rows('apps').length });
  }
  return out({ ok: false, error: 'unknown' });
}
function fmtDate(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Almaty', 'yyyy-MM-dd');
  const s = String(v || ''); return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '';
}

/* ---------- жазу ---------- */
function doPost(e) {
  let b; try { b = JSON.parse(e.postData.contents); } catch (x) { return out({ ok: false, error: 'bad json' }); }
  if (b.hp) return out({ ok: true }); // бот-тұзақ
  try {
    switch (b.a) {
      case 'app': return out(addApp(b));
      case 'status': return out(status(b));
      case 'eval': return out(addEval(b));
      case 'q': return out(addQ(b));
      case 'login': return out(login(b));
      case 'admin': return out(admin(b));
    }
    return out({ ok: false, error: 'unknown' });
  } catch (x) { return out({ ok: false, error: String(x.message || x) }); }
}

function addApp(b) {
  if (tooMany()) return { ok: false, error: 'Көп сұраныс. Бір минуттан соң қайталаңыз.' };
  const contest = b.contest === 'daryn' ? 'daryn' : 'zerde';
  const grade = Number(b.grade);
  const okGrade = contest === 'zerde' ? grade >= 2 && grade <= 7 : grade >= 8 && grade <= 11;
  const f = { name: clip(b.name, 100), topic: clip(b.topic, 300), lead: clip(b.lead, 100), abs: clip(b.abs, 2000) };
  if (!okGrade || !f.name || !f.topic || !f.lead || !f.abs || b.consent !== true) return { ok: false, error: 'Деректер толық емес.' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const year = new Date().getFullYear();
    const no = 'Ө-' + year + '-' + String(rows('apps').length + 1).padStart(4, '0');
    const code = String(Math.floor(100000 + Math.random() * 900000));
    sheet('apps').appendRow([no, code, now(), contest === 'zerde' ? '«Зерде»' : '«Дарын»', grade, safe(f.name), safe(clip(b.co, 100)), clip(b.dir, 60), clip(b.sec, 80),
      safe(f.topic), safe(f.lead), safe(clip(b.phone, 30)), clip(b.stage, 40), safe(f.abs), STATUSES[0]]);
    return { ok: true, no, code };
  } finally { lock.releaseLock(); }
}

function status(b) {
  const list = Array.isArray(b.items) ? b.items.slice(0, 20) : [];
  const all = rows('apps');
  return { ok: true, items: list.map(it => { const r = all.find(x => x[0] === it.no && String(x[1]) === String(it.code)); return r ? { no: r[0], status: r[14] } : { no: it.no, status: null }; }) };
}

function addEval(b) {
  if (tooMany()) return { ok: false, error: 'Көп сұраныс.' };
  const sc = (Array.isArray(b.sc) ? b.sc : []).map(Number);
  if (sc.length !== 8 || sc.some(x => !(x >= 1 && x <= 5)) || !clip(b.mentor, 100)) return { ok: false, error: 'Деректер толық емес.' };
  const avg = Math.round(sc.reduce((a, c) => a + c, 0) / 8 * 100) / 100;
  sheet('evals').appendRow([nowId(), now(), safe(clip(b.mentor, 100)), clip(b.month, 40), Math.max(0, Math.min(30, Number(b.visits) || 0))].concat(sc, [avg, safe(clip(b.comment, 1500)), safe(clip(b.name, 100))]));
  return { ok: true };
}

function addQ(b) {
  if (tooMany()) return { ok: false, error: 'Көп сұраныс.' };
  const text = clip(b.text, 2000); if (!text) return { ok: false, error: 'Мәтін бос.' };
  const type = b.type === 'psy' ? 'psy' : 'att';
  sheet('qs').appendRow([nowId(), now(), type, clip(b.topic, 80), safe(text), safe(clip(b.name, 120)), '', false, false]);
  return { ok: true };
}

function login(b) {
  const c = CacheService.getScriptCache(); const k = 'login' + Math.floor(Date.now() / 600000);
  const n = Number(c.get(k) || 0) + 1; c.put(k, String(n), 700);
  if (n > 20) return { ok: false, error: 'Тым көп әрекет. 10 минуттан соң қайталаңыз.' };
  if (String(b.pw || '') !== PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD')) return { ok: false, error: 'Құпия сөз қате.' };
  const exp = Date.now() + 12 * 3600 * 1000;
  return { ok: true, token: exp + '.' + sign(exp) };
}

/* ---------- басқару (тек құпия сөзбен) ---------- */
function findRow(k, id) {
  const sh = sheet(k); const n = sh.getLastRow(); if (n < 2) return 0;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}
function admin(b) {
  if (!tokenOk(b.token)) return { ok: false, auth: true, error: 'Қайта кіріңіз.' };
  const op = b.op; let r;
  if (op === 'all') {
    return { ok: true,
      apps: rows('apps').map(x => ({ no: x[0], at: String(x[2]), contest: x[3], grade: x[4], name: x[5], co: x[6], dir: x[7], sec: x[8], topic: x[9], lead: x[10], phone: x[11], stage: x[12], abs: x[13], status: x[14] })),
      evals: rows('evals').map(x => ({ id: x[0], at: String(x[1]), mentor: x[2], month: x[3], visits: Number(x[4]) || 0, sc: x.slice(5, 13).map(Number), comment: x[14], name: x[15] })),
      qs: rows('qs').map(x => ({ id: x[0], at: String(x[1]), type: x[2], topic: x[3], text: x[4], name: x[5], answer: x[6], pub: x[7] === true, done: x[8] === true })),
      dl: rows('dl').map(x => ({ id: String(x[0]), t: x[1], d: fmtDate(x[2]) })),
      md: Object.fromEntries(rows('md').map(x => [x[0], (() => { try { return JSON.parse(x[1]); } catch (e) { return {}; } })()])),
      statuses: STATUSES };
  }
  if (op === 'setStatus') { r = findRow('apps', b.no); if (!r || STATUSES.indexOf(b.status) < 0) return { ok: false, error: 'Табылмады.' }; sheet('apps').getRange(r, 15).setValue(b.status); return { ok: true }; }
  if (op === 'delApp') { r = findRow('apps', b.no); if (r) sheet('apps').deleteRow(r); return { ok: true }; }
  if (op === 'answer') { r = findRow('qs', b.id); if (!r) return { ok: false, error: 'Табылмады.' }; sheet('qs').getRange(r, 7, 1, 2).setValues([[safe(clip(b.answer, 3000)), b.pub !== false]]); return { ok: true }; }
  if (op === 'done') { r = findRow('qs', b.id); if (r) sheet('qs').getRange(r, 9).setValue(b.val === true); return { ok: true }; }
  if (op === 'delQ') { r = findRow('qs', b.id); if (r) sheet('qs').deleteRow(r); return { ok: true }; }
  if (op === 'addDl') { if (!/^\d{4}-\d{2}-\d{2}$/.test(b.d) || !clip(b.t, 200)) return { ok: false, error: 'Деректер толық емес.' }; sheet('dl').appendRow([nowId(), safe(clip(b.t, 200)), b.d]); return { ok: true }; }
  if (op === 'delDl') { r = findRow('dl', b.id); if (r) sheet('dl').deleteRow(r); return { ok: true }; }
  if (op === 'mdocs') { const m = clip(b.mentor, 100); r = findRow('md', m); const v = JSON.stringify(b.docs || {}); if (r) sheet('md').getRange(r, 2).setValue(v); else sheet('md').appendRow([m, v]); return { ok: true }; }
  return { ok: false, error: 'unknown op' };
}
