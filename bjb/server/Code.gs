// ─────────────────────────────────────────────────────────────
//  БЖБ/ТЖБ платформасының сервері (Google Apps Script)
//  1) Төмендегі құпиясөзді өзгертіңіз (кемінде 8 таңба).
//  2) Deploy → New deployment → Web app
//     Execute as: Me,  Who has access: Anyone
//  3) Шыққан /exec сілтемесін сайттағы config.js файлына қойыңыз.
// ─────────────────────────────────────────────────────────────
const TEACHER_PASSWORD = 'ОСЫНЫ-ӨЗГЕРТІҢІЗ';

const SHEETS = {
  tests: { name: 'Жұмыстар', head: ['id', 'код', 'тақырып', 'сынып', '', '', '', '', 'дерек (өзгертпеңіз)'] },
  tries: { name: 'Нәтижелер', head: ['id', 'кілт', 'оқушы', 'сынып', 'балл', 'макс. балл', 'беттен шығу саны', 'минут', 'дерек (өзгертпеңіз)'] },
  cls: { name: 'Сыныптар', head: ['id', 'кілт', 'сынып', 'тіл', 'оқушы саны', '', '', '', 'дерек (өзгертпеңіз)'] }
};
const DATA_COL = 9, CHUNK = 45000;

function doGet() { return ContentService.createTextOutput('БЖБ/ТЖБ сервері жұмыс істеп тұр. Осы беттің /exec сілтемесін config.js файлына қойыңыз.'); }
function doPost(e) {
  let out;
  try { out = makeCore(sheetDb_(), env_()).handle(JSON.parse(e.postData.contents)); }
  catch (x) { out = { ok: false, err: x.user ? x.message : 'Сервер қатесі: ' + x.message, code: x.code || '' }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function env_() {
  const cache = CacheService.getScriptCache();
  const err = (m, code) => { const e = new Error(m); e.user = true; e.code = code || ''; return e; };
  return {
    now: () => Date.now(), uid: () => Utilities.getUuid(), rand: Math.random,
    login(p) {
      if (TEACHER_PASSWORD === 'ОСЫНЫ-ӨЗГЕРТІҢІЗ' || TEACHER_PASSWORD.length < 8) throw err('Алдымен Code.gs файлында TEACHER_PASSWORD құпиясөзін өзгертіңіз (кемінде 8 таңба).');
      const bad = Number(cache.get('bad') || 0);
      if (bad >= 20) throw err('Қате әрекет көп болды. 10 минуттан кейін қайталаңыз.');
      if (p !== TEACHER_PASSWORD) { cache.put('bad', String(bad + 1), 600); throw err('Құпиясөз қате.'); }
      const tk = Utilities.getUuid(); cache.put('tk' + tk, '1', 21600); return tk;
    },
    isTeacher(tk) { if (!tk || !cache.get('tk' + tk)) return false; cache.put('tk' + tk, '1', 21600); return true; },
    memo(k, fn) { const c = cache.get('m' + k); if (c) return JSON.parse(c); const v = fn(); try { cache.put('m' + k, JSON.stringify(v), 60); } catch (e) {} return v; },
    forget() { cache.remove('mmenu'); },
    lock(fn) {
      const l = LockService.getScriptLock();
      if (!l.tryLock(20000)) throw err('Сервер бос емес, қайталап жатырмыз.', 'busy');
      try { const r = fn(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); }
    }
  };
}

function sheetDb_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), cache = CacheService.getScriptCache();
  const sh = c => {
    let s = ss.getSheetByName(SHEETS[c].name);
    if (!s) { s = ss.insertSheet(SHEETS[c].name); s.getRange(1, 1, 1, DATA_COL).setValues([SHEETS[c].head]).setFontWeight('bold'); s.setFrozenRows(1); }
    return s;
  };
  const parse = cells => { const j = cells.map(x => String(x)).filter(x => x[0] === '~').map(x => x.slice(1)).join(''); return j ? JSON.parse(j) : null; };
  // Мәтін «=» таңбасынан басталса, кесте оны формула деп түсінбеуі керек
  const safe = v => typeof v === 'string' && /^[=+\-@'\d]/.test(v) ? "'" + v : v;
  const seek = (s, col, val) => {
    const last = s.getLastRow(); if (last < 2) return 0;
    const f = s.getRange(2, col, last - 1, 1).createTextFinder(val).matchEntireCell(true).findNext();
    return f ? f.getRow() : 0;
  };
  const rowOf = (c, s, id) => {
    const k = 'r' + id, r = Number(cache.get(k) || 0);
    if (r && r <= s.getLastRow() && s.getRange(r, 1).getValue() === id) return r;
    const n = seek(s, 1, id); if (n) cache.put(k, String(n), 21600); return n;
  };
  const read = (s, r) => parse(s.getRange(r, DATA_COL, 1, Math.max(1, s.getLastColumn() - DATA_COL + 1)).getValues()[0]);
  return {
    get(c, id) { const s = sh(c), r = rowOf(c, s, String(id)); return r ? read(s, r) : null; },
    find(c, key) { const s = sh(c), r = seek(s, 2, key); return r ? read(s, r) : null; },
    put(c, id, obj, cols) {
      const s = sh(c), j = JSON.stringify(obj), parts = [];
      for (let i = 0; i < j.length; i += CHUNK) parts.push('~' + j.slice(i, i + CHUNK));
      const r = rowOf(c, s, id) || s.getLastRow() + 1, need = DATA_COL - 1 + parts.length;
      if (s.getMaxColumns() < need) s.insertColumnsAfter(s.getMaxColumns(), need - s.getMaxColumns());
      if (s.getMaxRows() < r) s.insertRowsAfter(s.getMaxRows(), 50);
      while (cols.length < DATA_COL - 2) cols.push('');
      const row = [id].concat(cols.map(safe), parts);
      while (row.length < s.getLastColumn()) row.push('');
      s.getRange(r, 1, 1, row.length).setValues([row]).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    },
    keys(c) { const s = sh(c), n = s.getLastRow(); return n < 2 ? [] : s.getRange(2, 2, n - 1, 1).getValues().map(r => r[0]).filter(String); },
    list(c, prefix) {
      const s = sh(c), n = s.getLastRow(); if (n < 2) return [];
      return s.getRange(2, 1, n - 1, s.getLastColumn()).getValues().filter(r => r[0] && (!prefix || String(r[1]).indexOf(prefix) === 0)).map(r => parse(r.slice(DATA_COL - 1))).filter(Boolean);
    },
    // Жол өшірілмейді, тек тазаланады: басқа оқушылардың жол нөмірі жылжымауы керек
    del(c, id) { const s = sh(c), r = rowOf(c, s, id); if (r) { s.getRange(r, 1, 1, s.getLastColumn()).clearContent(); cache.remove('r' + id); } }
  };
}

// Платформаның ортақ логикасы: серверде де (Google Apps Script), демо режимде де осы код жұмыс істейді.
function makeCore(db, env) {
  const GRACE = 60000;
  const fail = (m, code) => { const e = new Error(m); e.user = true; e.code = code || ''; throw e; };
  const str = (v, n) => String(v == null ? '' : v).slice(0, n).trim();
  const num = (v, lo, hi, d) => { v = Number(v); return isFinite(v) ? Math.min(hi, Math.max(lo, v)) : d; };
  const norm = s => String(s == null ? '' : s).toLowerCase().replace(/ё/g, 'е').replace(/[«»"'.,;:!?()]/g, ' ').replace(/[–—]/g, '-').replace(/\s+/g, ' ').trim();
  const empty = a => a == null || a === '' || (Array.isArray(a) && !a.some(x => x !== '' && x != null));

  function rng(seed) {
    let h = 2166136261;
    for (let i = 0; i < seed.length; i++) h = Math.imul(h ^ seed.charCodeAt(i), 16777619);
    return () => { h = (h + 0x6D2B79F5) | 0; let t = Math.imul(h ^ (h >>> 15), 1 | h); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };
  }
  function mix(arr, seed) {
    const a = arr.slice(), r = rng(seed);
    for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(r() * (i + 1)); const x = a[i]; a[i] = a[j]; a[j] = x; }
    return a;
  }

  // Автоматты балл. null = мұғалім өзі тексереді
  function auto(q, a) {
    if (empty(a)) return 0;
    if (q.k === 'one') return a === q.c[0] ? q.p : 0;
    if (q.k === 'multi') {
      if (!Array.isArray(a)) return 0;
      const hit = a.filter(x => q.c.indexOf(x) >= 0).length;
      return Math.round(Math.max(0, hit - (a.length - hit)) / q.c.length * q.p * 2) / 2;
    }
    if (q.k === 'match') return Array.isArray(a) ? Math.round(q.m.filter((m, i) => a[i] === m[1]).length / q.m.length * q.p * 2) / 2 : 0;
    if (q.k === 'short') return q.a.split('|').some(x => norm(x) === norm(a)) ? q.p : 0;
    return null;
  }
  // Нұсқалар: v=0 барлығына ортақ, v=1,2 тек сол нұсқаға
  const vars = test => test.qs.map(q => q.v || 0).filter((v, i, a) => v && a.indexOf(v) === i).sort();
  const qsOf = (test, v) => test.qs.filter(q => !q.v || q.v === (v || vars(test)[0]));
  const maxOf = test => qsOf(test).reduce((s, q) => s + q.p, 0);
  function score(test, t) {
    const pts = {}; let sum = 0, max = 0, wait = 0;
    qsOf(test, t.v).forEach(q => {
      max += q.p;
      const m = t.man[q.id], v = m == null ? auto(q, t.ans[q.id]) : Math.min(m, q.p);
      pts[q.id] = v;
      if (v == null) wait++; else sum += v;
    });
    return { pts: pts, sum: sum, max: max, wait: wait };
  }
  const outs = t => t.ev.filter(e => e.y === 'leave' || e.y === 'blur').length;

  // Сыныптар тізімі
  const rosters = () => db.list('cls').sort((a, b) => a.cls.localeCompare(b.cls, 'kk', { numeric: true }));
  const ofTest = t => { const w = t.rs || []; return w.length ? rosters().filter(c => w.indexOf(c.id) >= 0) : []; };
  // Бір жұмысты әр сыныпқа бөлек ашуға болады
  const onList = t => (t.rs || []).length ? (t.on || (t.open ? t.rs : [])).filter(x => t.rs.indexOf(x) >= 0) : [];
  const isOpen = t => (t.rs || []).length ? onList(t).length > 0 : !!t.open;
  const fold = s => norm(s).replace(/[әқңөұүіһғйы]/g, c => ({ 'ә': 'а', 'қ': 'к', 'ң': 'н', 'ө': 'о', 'ұ': 'у', 'ү': 'у', 'і': 'и', 'һ': 'х', 'ғ': 'г', 'й': 'и', 'ы': 'и' })[c]);
  const tryKey = (tid, cls, name) => tid + '|' + norm(cls) + '|' + norm(name);

  function getTest(id) { return db.get('tests', id) || fail('Жұмыс табылмады. Кодты тексеріңіз.'); }
  function getTry(id) { return db.get('tries', id) || fail('Оқушы жұмысы табылмады.', 'gone'); }
  function putTest(t) { if (env.forget) env.forget(); db.put('tests', t.id, t, [t.id, t.title, t.cls]); }
  function putTry(t, test) {
    const s = test ? score(test, t) : null;
    if (s) t.res = [s.sum, s.max];
    db.put('tries', t.id, t, [t.key, t.name, t.cls, t.res ? t.res[0] : '', t.res ? t.res[1] : '', outs(t), t.sub ? Math.round((t.sub - t.start) / 6000) / 10 : '']);
  }

  // Оқушыға дұрыс жауапсыз жіберіледі
  function forStudent(test, t) {
    let list = qsOf(test, t.v);
    if (test.shuf) { // тек бір бөлімнің ішінде араластырылады
      const g = []; list.forEach(q => { const l = g[g.length - 1]; l && l[0].h === q.h ? l.push(q) : g.push([q]); });
      list = [].concat.apply([], g.map(x => mix(x, t.id)));
    }
    const qs = list.map(q => {
      const r = { id: q.id, k: q.k, text: q.text, p: q.p, img: q.img || '', h: q.h || '' };
      if (q.k === 'table') r.f = q.f;
      if (q.k === 'one' || q.k === 'multi') { const o = q.o.map((x, i) => [i, x]); r.o = test.shuf ? mix(o, t.id + q.id) : o; }
      if (q.k === 'match') { r.l = q.m.map(m => m[0]); r.r = mix(q.m.map(m => m[1]).concat(q.x || []).filter((x, i, a) => a.indexOf(x) === i), t.id + q.id); }
      return r;
    });
    return { aid: t.id, token: t.token, name: t.name, cls: t.cls, now: env.now(), start: t.start, deadline: t.deadline, sub: t.sub || 0,
      test: { id: test.id, kind: test.kind, title: test.title, subject: test.subject, limit: test.limit, fs: test.fs, lang: test.lang || 'kk' }, forg: t.forg || 0, qs: qs,
      st: { seq: t.seq, ans: t.ans, t: t.t, done: t.done, cur: t.cur, ev: t.ev }, result: t.sub ? result(test, t) : null };
  }
  function result(test, t) {
    if (!test.show) return {};
    const s = score(test, t); return { sum: s.sum, max: s.max, wait: s.wait };
  }
  function cleanTest(d, old) {
    const qs = (Array.isArray(d.qs) ? d.qs : []).slice(0, 60).map((q, i) => {
      const n = i + 1 + '-тапсырма: ';
      const r = { id: str(q.id, 12) || env.uid().slice(0, 8), k: q.k, text: str(q.text, 6000), p: Math.round(num(q.p, 1, 100, 1)), img: /^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+/=]+$/.test(q.img || '') ? q.img : '', crit: str(q.crit, 3000), h: str(q.h, 300), v: Math.round(num(q.v, 0, 4, 0)) };
      if (!r.text) fail(n + 'сұрақ мәтіні жоқ.');
      if (q.k === 'one' || q.k === 'multi') {
        r.o = []; r.c = [];
        (q.o || []).slice(0, 10).forEach((x, j) => { x = str(x, 1000); if (x) { if ((q.c || []).indexOf(j) >= 0) r.c.push(r.o.length); r.o.push(x); } });
        if (r.o.length < 2) fail(n + 'кемінде екі нұсқа керек.');
        if (!r.c.length) fail(n + 'дұрыс жауап белгіленбеген.');
        if (q.k === 'one') r.c = r.c.slice(0, 1);
      } else if (q.k === 'match') {
        r.m = (q.m || []).slice(0, 12).map(m => [str(m[0], 500), str(m[1], 500)]).filter(m => m[0] && m[1]);
        if (r.m.length < 2) fail(n + 'кемінде екі жұп керек.');
        r.x = (Array.isArray(q.x) ? q.x : []).slice(0, 6).map(x => str(x, 500)).filter(Boolean);
      } else if (q.k === 'table') {
        r.f = (Array.isArray(q.f) ? q.f : []).slice(0, 24).map(x => [str(x[0], 300), str(x[1], 300)]).filter(x => x[0] || x[1]);
        if (!r.f.length) fail(n + 'кемінде бір өріс керек.');
      } else if (q.k === 'short') {
        r.a = str(q.a, 500); if (!norm(r.a)) fail(n + 'дұрыс жауап жазылмаған.');
      } else if (q.k !== 'open') fail(n + 'түрі белгісіз.');
      return r;
    });
    if (!qs.length) fail('Кемінде бір тапсырма қосыңыз.');
    const title = str(d.title, 200); if (!title) fail('Тақырыбын жазыңыз.');
    return { id: old ? old.id : '', at: old ? old.at : env.now(), open: old ? old.open : false, on: old ? old.on || null : null, pap: old ? old.pap || {} : {}, kind: d.kind === 'ТЖБ' ? 'ТЖБ' : 'БЖБ', title: title, subject: str(d.subject, 100), cls: str(d.cls, 60),
      min: Math.round(num(d.min, 1, 240, 40)), limit: Math.round(num(d.limit, 0, 20, 0)), shuf: !!d.shuf, fs: !!d.fs, show: !!d.show, lang: d.lang === 'ru' ? 'ru' : 'kk', rs: (Array.isArray(d.rs) ? d.rs : []).slice(0, 20).map(x => str(x, 30)), qs: qs };
  }
  function brief(test, t) {
    const s = score(test, t), now = env.now();
    return { id: t.id, name: t.name, cls: t.cls, start: t.start, deadline: t.deadline, sub: t.sub || 0, why: t.why || '', late: t.late || 0, seen: t.seen, away: !t.sub && t.away, cur: t.cur, v: vars(test).length ? t.v || vars(test)[0] : 0,
      n: qsOf(test, t.v).filter(q => !empty(t.ans[q.id])).length, sum: s.sum, max: s.max, wait: s.wait, pts: s.pts, t: t.t, done: t.done, outs: outs(t), sig: t.ev.length,
      awayMs: t.ev.reduce((x, e) => x + (e.d || 0), 0), over: !t.sub && now > t.deadline + GRACE, rejoin: !!t.rejoin };
  }

  function mergeState(t, s) {
    if (!s || typeof s !== 'object') return;
    const evs = {}; t.ev.forEach(e => evs[e.id] = e);
    (Array.isArray(s.ev) ? s.ev : []).slice(-200).forEach(e => {
      if (['leave', 'blur', 'fs', 'copy', 'paste', 'reload'].indexOf(e.y) < 0) return;
      const id = str(e.id, 16), o = evs[id];
      evs[id] = { id: id, y: e.y, at: num(e.at, 0, 1e9, 0), d: Math.max(num(e.d, 0, 1e9, 0), o ? o.d || 0 : 0), q: str(e.q, 12) };
    });
    t.ev = Object.keys(evs).map(k => evs[k]).sort((a, b) => a.at - b.at).slice(0, 300);
    const seq = num(s.seq, 0, 1e9, 0);
    if (seq < t.seq) return; // ескі дерек кешігіп келсе, жаңасын өшірмейді
    t.seq = seq; t.away = !!s.away; t.cur = num(s.cur, 0, 99, 0);
    const take = (o, f) => { const r = {}; Object.keys(o || {}).slice(0, 60).forEach(k => { const v = f(o[k]); if (v !== undefined) r[str(k, 12)] = v; }); return r; };
    t.ans = take(s.ans, v => typeof v === 'string' ? v.slice(0, 4000) : typeof v === 'number' ? v : Array.isArray(v) ? v.slice(0, 24).map(x => typeof x === 'number' ? x : String(x == null ? '' : x).slice(0, 1000)) : undefined);
    t.t = take(s.t, v => Math.round(num(v, 0, 1e9, 0)));
    t.done = take(s.done, v => Math.round(num(v, 0, 1e9, 0)));
  }

  const pub = {
    info(r) {
      const t = getTest('t' + str(r.code, 6));
      const on = onList(t), cl = ofTest(t).filter(c => on.indexOf(c.id) >= 0).map(c => c.cls);
      return { lang: t.lang || 'kk', classes: cl, kind: t.kind, title: t.title, subject: t.subject, cls: t.cls, min: t.min, n: qsOf(t).length, max: maxOf(t), open: isOpen(t), limit: t.limit, fs: t.fs };
    },
    // Кодсыз кіру: сыныптар және оларға ашық тұрған жұмыстар (есімдер көрсетілмейді)
    menu() {
      const f = () => {
        const ts = db.list('tests').filter(t => (t.rs || []).length && isOpen(t));
        const ord = t => (t.kind === 'ТЖБ' ? '2' : '1') + t.subject + t.title;
        return { classes: rosters().map(c => ({ cls: c.cls, lang: c.lang, works: ts.filter(t => onList(t).indexOf(c.id) >= 0).sort((a, b) => ord(a).localeCompare(ord(b), 'kk', { numeric: true })).map(t => ({ code: t.id.slice(1), kind: t.kind, title: t.title, subject: t.subject, min: t.min, n: qsOf(t).length, max: maxOf(t) })) })) };
      };
      return env.memo ? env.memo('menu', f) : f();
    },
    // Тізім толық берілмейді: тегінің немесе атының алғашқы 3 әрпі бойынша ғана ізделеді
    who(r) {
      const t = getTest('t' + str(r.code, 6)), on = onList(t), q = fold(str(r.q, 40));
      if (q.length < 3) fail('Кемінде 3 әріп жазыңыз.');
      const c = ofTest(t).filter(x => on.indexOf(x.id) >= 0 && norm(x.cls) === norm(r.cls))[0] || fail('Мұғалім бұл жұмысты әлі ашқан жоқ немесе жауып қойды.');
      return { names: c.names.filter(n => fold(n).indexOf(q) === 0 || fold(n).split(' ').some(w => w.indexOf(q) === 0)).slice(0, 8) };
    },
    start(r) {
      const test = getTest('t' + str(r.code, 6)), name = str(r.name, 80).replace(/\s+/g, ' '), cls = str(r.cls, 20).replace(/\s+/g, '');
      if (norm(name).split(' ').length < 2) fail('Тегіңіз бен атыңызды толық жазыңыз.');
      if (!cls) fail('Сыныбыңызды жазыңыз.');
      const rl = ofTest(test), me = rl.filter(c => norm(c.cls) === norm(cls))[0], idx = me ? me.names.map(norm).indexOf(norm(name)) : -1;
      if (rl.length && idx < 0) fail('Атыңызды сынып тізімінен таңдаңыз.');
      if (me && ((test.pap || {})[me.id] || []).map(norm).indexOf(norm(name)) >= 0) fail('Сен бұл жұмысты қағазбен тапсырғансың. Қате болса, мұғалімге айт.');
      const key = tryKey(test.id, cls, name), old = db.find('tries', key);
      if (old) {
        if (!old.rejoin) fail('Бұл атпен жұмыс басталып қойған. Басқа телефоннан жалғастыру үшін мұғалімнен рұқсат сұраңыз.');
        old.rejoin = false; old.token = env.uid(); putTry(old, test); return forStudent(test, old);
      }
      if (rl.length ? onList(test).indexOf(me.id) < 0 : !test.open) fail('Мұғалім бұл жұмысты әлі ашқан жоқ немесе жауып қойды.');
      const now = env.now(), vs = vars(test);
      const t = { v: vs.length ? vs[(idx < 0 ? Math.floor(env.rand() * vs.length) : idx) % vs.length] : 0, id: 'a' + env.uid().replace(/-/g, '').slice(0, 12), tid: test.id, key: key, name: name, cls: cls, token: env.uid(), start: now, deadline: now + test.min * 60000, limit: test.limit,
        sub: 0, why: '', late: 0, seen: now, seq: 0, ans: {}, t: {}, done: {}, cur: 0, away: false, ev: [], man: {}, forg: 0 };
      putTry(t); return forStudent(test, t);
    },
    resume(r) {
      const t = getTry(str(r.aid, 20)); if (t.token !== r.token) fail('Жұмыс басқа құрылғыда ашылған.', 'gone');
      return forStudent(getTest(t.tid), t);
    },
    save(r) {
      const t = getTry(str(r.aid, 20)), now = env.now(); if (t.token !== r.token) fail('Жұмыс басқа құрылғыда ашылған.', 'gone');
      if (!t.sub) {
        mergeState(t, r.st); t.seen = now;
        const lim = t.limit && outs(t) - (t.forg || 0) >= t.limit;
        if (r.submit || lim) {
          t.sub = now; t.away = false; t.why = lim ? 'limit' : r.submit === 'time' ? 'time' : 'self';
          if (now > t.deadline + GRACE) t.late = now - t.deadline;
        }
        putTry(t, t.sub ? getTest(t.tid) : null);
      }
      return { now: now, deadline: t.deadline, sub: t.sub, why: t.why, forg: t.forg || 0, result: t.sub ? result(getTest(t.tid), t) : null };
    }
  };
  const adm = {
    tests() {
      const n = {}; db.keys('tries').forEach(k => { k = String(k).split('|')[0]; n[k] = (n[k] || 0) + 1; });
      return { list: db.list('tests').map(t => ({ id: t.id, at: t.at, kind: t.kind, title: t.title, subject: t.subject, cls: t.cls, min: t.min, open: isOpen(t), rs: ofTest(t).map(c => ({ id: c.id, cls: c.cls, on: onList(t).indexOf(c.id) >= 0 })), vars: vars(t).length, n: qsOf(t).length, max: maxOf(t), tries: n[t.id] || 0 })).sort((a, b) => b.at - a.at) };
    },
    test(r) { return { test: getTest(r.id) }; },
    saveTest(r) {
      const old = r.test.id ? getTest(r.test.id) : null, t = cleanTest(r.test, old);
      if (JSON.stringify(t).length > 900000) fail('Суреттер тым көп. Бірнешеуін алып тастаңыз.');
      if (!t.id) { do t.id = 't' + (100000 + Math.floor(env.rand() * 900000)); while (db.get('tests', t.id)); }
      putTest(t); return { id: t.id };
    },
    setOpen(r) {
      const t = getTest(r.id), on = onList(t);
      if ((t.rs || []).length) { t.on = r.c ? on.filter(x => x !== r.c).concat(r.open ? [r.c] : []) : r.open ? t.rs.slice() : []; t.open = t.on.length > 0; } else t.open = !!r.open;
      putTest(t); return {};
    },
    delTest(r) { db.list('tries', r.id + '|').forEach(t => db.del('tries', t.id)); db.del('tests', r.id); if (env.forget) env.forget(); return {}; },
    live(r) {
      const test = getTest(r.id), list = db.list('tries', test.id + '|'), seen = {}; list.forEach(t => seen[t.key] = 1);
      const miss = ofTest(test).map(c => ({ cls: c.cls, id: c.id, names: c.names.filter(n => !seen[tryKey(test.id, c.cls, n)] && ((test.pap || {})[c.id] || []).indexOf(n) < 0), paper: ((test.pap || {})[c.id] || []).filter(n => c.names.indexOf(n) >= 0) }));
      return { now: env.now(), test: test, list: list.map(t => brief(test, t)), miss: miss };
    },
    // Қағазбен тапсырғандар: олар «бастамағандар» тізімінен шығады және онлайн бастай алмайды
    paper(r) { const t = getTest(r.id), c = db.get('cls', str(r.c, 30)) || fail('Сынып табылмады.'); t.pap = t.pap || {}; t.pap[c.id] = c.names.filter(n => (Array.isArray(r.names) ? r.names : []).indexOf(n) >= 0); putTest(t); return {}; },
    openAll(r) { db.list('tests').forEach(t => { if (!(t.rs || []).length) return; t.on = r.open ? t.rs.slice() : []; t.open = !!r.open; putTest(t); }); return {}; },
    // Қағазға шығару үшін барлық жауап
    answers(r) { const test = getTest(r.id); return { now: env.now(), test: test, list: db.list('tries', test.id + '|').map(t => { const b = brief(test, t); b.ans = t.ans; b.ev = t.ev; return b; }) }; },
    rosters() { return { list: rosters() }; },
    saveRoster(r) {
      const cls = str(r.cls, 20).replace(/\s+/g, ''), seen = {};
      const names = (Array.isArray(r.names) ? r.names : []).slice(0, 60).map(n => str(n, 80).replace(/\s+/g, ' ')).filter(n => n && !seen[norm(n)] && (seen[norm(n)] = 1));
      if (!cls) fail('Сынып атын жазыңыз.');
      if (!names.length) fail('Кемінде бір оқушы жазыңыз.');
      const bad = names.filter(n => norm(n).split(' ').length < 2); if (bad.length) fail('Тегі мен аты толық емес: ' + bad.slice(0, 3).join(', '));
      const c = { id: 'c-' + norm(cls), cls: cls, lang: r.lang === 'ru' ? 'ru' : 'kk', names: names };
      if (env.forget) env.forget();
      db.put('cls', c.id, c, [c.id, c.cls, c.lang, names.length]); return { id: c.id };
    },
    delRoster(r) { db.del('cls', str(r.id, 30)); if (env.forget) env.forget(); return {}; },
    attempt(r) { const t = getTry(r.aid), test = getTest(t.tid), b = brief(test, t); b.ans = t.ans; b.man = t.man; b.ev = t.ev; return { test: test, a: b, now: env.now() }; },
    grade(r) {
      const t = getTry(r.aid), test = getTest(t.tid), q = test.qs.filter(x => x.id === r.q)[0] || fail('Тапсырма табылмады.');
      if (r.v === '' || r.v == null) delete t.man[q.id]; else t.man[q.id] = num(r.v, 0, q.p, 0);
      putTry(t, test); return { a: brief(test, t) };
    },
    finish(r) { const t = getTry(r.aid); if (!t.sub) { t.sub = env.now(); t.why = 'teacher'; t.away = false; putTry(t, getTest(t.tid)); } return {}; },
    reopen(r) { const t = getTry(r.aid); if (t.sub || env.now() > t.deadline) t.deadline = Math.max(t.deadline, env.now() + 600000); t.sub = 0; t.why = ''; t.late = 0; t.rejoin = true; t.forg = outs(t); putTry(t); return {}; },
    extend(r) { const t = getTry(r.aid); if (t.sub) fail('Жұмыс тапсырылып қойған.'); t.deadline = Math.max(t.deadline, env.now()) + 300000; putTry(t); return {}; }
  };
  const READ = ['info', 'menu', 'who', 'resume', 'rosters', 'tests', 'test', 'live', 'attempt', 'answers'];
  return {
    score: score, auto: auto,
    handle(r) {
      let out;
      if (r.do === 'login') out = { tk: env.login(String(r.pass || '')) };
      else {
        const own = o => Object.prototype.hasOwnProperty.call(o, r.do);
        const f = own(pub) ? pub[r.do] : own(adm) ? adm[r.do] : fail('Белгісіз сұраныс.');
        if (own(adm) && !env.isTeacher(r.tk)) fail('Мұғалім ретінде қайта кіріңіз.', 'auth');
        out = READ.indexOf(r.do) >= 0 ? f(r) : env.lock(() => f(r));
      }
      out.ok = true; return out;
    }
  };
}
