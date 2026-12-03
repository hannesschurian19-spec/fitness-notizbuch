'use strict';
/* Hannes Pumper Notizbuch – Fitness-Tracker
   Daten: OneDrive/<folder>/Fitness.xlsx (ein Blatt pro Übung), trainings.json, Fotos/ */

// =====================================================================
// Konfiguration & Konstanten
// =====================================================================
const CFG = window.APP_CONFIG || {};
const FOLDER = CFG.folder || 'Fitness';
const XLSX_NAME = 'Fitness.xlsx';
const TRAININGS_NAME = 'trainings.json';
const PHOTO_DIR = 'Fotos';
const DEMO = !CFG.clientId || new URLSearchParams(location.search).has('demo');

const LS = {
  wb: 'fn_wb',             // zuletzt geladene Excel (base64)
  trainings: 'fn_trainings',
  trDirty: 'fn_tr_dirty',  // Trainings lokal geändert, noch nicht hochgeladen
  ops: 'fn_ops',           // ausstehende Excel-Änderungen
  photoQ: 'fn_photoq',     // ausstehende Foto-Uploads/-Löschungen
  draft: 'fn_draft',       // laufendes Training
  tokens: 'fn_tokens',
};

const OV = 'Übungen';
const OV_HEAD = ['ID', 'Name', 'Typ', 'Blatt', 'Foto', 'Erstellt', 'Wdh von', 'Wdh bis'];
const EX_HEAD = ['Datum', 'Uhrzeit', 'Satz', 'Gewicht', 'Wiederholungen'];
const DATE_FMT = 'dd.mm.yyyy';

// =====================================================================
// Hilfsfunktionen
// =====================================================================
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const pad = n => String(n).padStart(2, '0');
const iso = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const hhmm = d => `${pad(d.getHours())}:${pad(d.getMinutes())}`;
const fmtNum = n => (n == null || n === '' || isNaN(n)) ? '' : String(Math.round(n * 100) / 100).replace('.', ',');
const parseNum = s => {
  if (s == null) return null;
  if (typeof s === 'number') return isFinite(s) ? s : null;
  const t = String(s).trim().replace(',', '.');
  if (t === '') return null;
  const n = Number(t);
  return isFinite(n) ? n : null;
};
const loadJSON = (k, d) => { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch { return d; } };
const saveJSON = (k, v) => localStorage.setItem(k, JSON.stringify(v));

function toast(msg) {
  const t = $('#toast');
  t.textContent = msg;
  t.classList.add('show');
  clearTimeout(toast._t);
  toast._t = setTimeout(() => t.classList.remove('show'), 2600);
}

// Excel-Datum (Seriennummer) <-> ISO-Text, ohne Zeitzonen-Fallen
const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
function isoToSerial(s) { const [y, m, d] = s.split('-').map(Number); return (Date.UTC(y, m - 1, d) - EXCEL_EPOCH) / 864e5; }
function toISODate(v) {
  if (v == null || v === '') return null;
  if (typeof v === 'number') {
    const d = new Date(EXCEL_EPOCH + Math.round(v * 864e5));
    return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  }
  if (v instanceof Date) return isNaN(v) ? null : iso(new Date(v.getTime() + 12 * 3600e3));
  const s = String(v).trim();
  let m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{2,4})$/);
  if (m) { let y = +m[3]; if (y < 100) y += 2000; return `${y}-${pad(+m[2])}-${pad(+m[1])}`; }
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return `${m[1]}-${pad(+m[2])}-${pad(+m[3])}`;
  return null;
}
function toTime(v) {
  if (v == null || v === '') return '';
  if (typeof v === 'number') { const mins = Math.round((v % 1) * 1440); return `${pad(Math.floor(mins / 60) % 24)}:${pad(mins % 60)}`; }
  if (v instanceof Date) return hhmm(new Date(v.getTime() + 30e3));
  const m = String(v).trim().match(/^(\d{1,2}):(\d{2})/);
  return m ? `${pad(+m[1])}:${m[2]}` : '';
}
const toTs = (date, time) => new Date(`${date}T${time || '00:00'}`).getTime();
const fmtDate = t => { const d = new Date(t); return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${d.getFullYear()}`; };
const fmtDateShort = t => { const d = new Date(t); return `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${String(d.getFullYear()).slice(2)}`; };

// Kleiner IndexedDB-Speicher für Fotos
const idb = (() => {
  let p;
  const open = () => p || (p = new Promise((res, rej) => {
    const r = indexedDB.open('fitness-notizbuch', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('kv');
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  }));
  const tx = async (mode, fn) => {
    const db = await open();
    return new Promise((res, rej) => {
      const t = db.transaction('kv', mode);
      const req = fn(t.objectStore('kv'));
      t.oncomplete = () => res(req && req.result);
      t.onerror = () => rej(t.error);
    });
  };
  return {
    get: k => tx('readonly', s => s.get(k)),
    set: (k, v) => tx('readwrite', s => s.put(v, k)),
    del: k => tx('readwrite', s => s.delete(k)),
  };
})();

// =====================================================================
// Anmeldung bei Microsoft (OAuth 2.0 Authorization Code + PKCE)
// =====================================================================
class AuthError extends Error { constructor() { super('Anmeldung erforderlich'); } }
const AUTH = 'https://login.microsoftonline.com/consumers/oauth2/v2.0';
const SCOPES = 'openid offline_access Files.ReadWrite';
const redirectUri = () => location.origin + location.pathname;
const b64url = buf => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');

async function login(silent = false) {
  const verifier = b64url(crypto.getRandomValues(new Uint8Array(32)));
  const challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
  const st = uid();
  sessionStorage.setItem('fn_pkce', JSON.stringify({ verifier, state: st, silent, hash: location.hash }));
  const p = new URLSearchParams({
    client_id: CFG.clientId, response_type: 'code', redirect_uri: redirectUri(), scope: SCOPES,
    code_challenge: challenge, code_challenge_method: 'S256', state: st, response_mode: 'query',
  });
  if (silent) p.set('prompt', 'none');
  location.assign(`${AUTH}/authorize?${p}`);
}

async function handleRedirect() {
  const q = new URLSearchParams(location.search);
  if (!q.has('code') && !q.has('error')) return;
  const saved = JSON.parse(sessionStorage.getItem('fn_pkce') || 'null');
  sessionStorage.removeItem('fn_pkce');
  history.replaceState(null, '', redirectUri() + (saved?.hash || ''));
  if (q.has('error')) {
    if (!saved?.silent) toast('Anmeldung fehlgeschlagen: ' + (q.get('error_description') || q.get('error')));
    return;
  }
  if (!saved || saved.state !== q.get('state')) { toast('Anmeldung ungültig, bitte erneut versuchen'); return; }
  await tokenRequest({ grant_type: 'authorization_code', code: q.get('code'), code_verifier: saved.verifier, redirect_uri: redirectUri() });
  sessionStorage.removeItem('fn_silent_tried');
}

async function tokenRequest(params) {
  const r = await fetch(`${AUTH}/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: CFG.clientId, scope: SCOPES, ...params }),
  });
  const j = await r.json();
  if (!r.ok) { const e = new Error(j.error_description || j.error || 'Token-Fehler'); e.auth = true; throw e; }
  const t = { access: j.access_token, refresh: j.refresh_token, exp: Date.now() + (j.expires_in - 120) * 1000 };
  saveJSON(LS.tokens, t);
  return t;
}

async function getToken() {
  let t = loadJSON(LS.tokens, null);
  if (t && t.exp > Date.now()) return t.access;
  if (t?.refresh) {
    try { t = await tokenRequest({ grant_type: 'refresh_token', refresh_token: t.refresh }); return t.access; }
    catch (e) { if (!e.auth) throw e; localStorage.removeItem(LS.tokens); }
  }
  throw new AuthError();
}

// =====================================================================
// Speicher: OneDrive (Microsoft Graph) oder lokaler Testmodus
// =====================================================================
const GRAPH = 'https://graph.microsoft.com/v1.0/me/drive/root:/';
const encPath = p => p.split('/').map(encodeURIComponent).join('/');

async function gfetch(path, opts = {}, suffix = ':/content') {
  const tok = await getToken();
  const r = await fetch(GRAPH + encPath(`${FOLDER}/${path}`) + suffix, {
    ...opts, headers: { ...(opts.headers || {}), Authorization: `Bearer ${tok}` },
  });
  if (r.status === 401) { localStorage.removeItem(LS.tokens); throw new AuthError(); }
  return r;
}
async function gGet(path) {
  const r = await gfetch(path, {}, '');
  if (r.status === 404) return null;
  if (!r.ok) throw new Error(`OneDrive-Fehler ${r.status}`);
  const meta = await r.json();
  const d = await fetch(meta['@microsoft.graph.downloadUrl']);
  if (!d.ok) throw new Error(`Download-Fehler ${d.status}`);
  return { etag: meta.eTag, data: await d.arrayBuffer() };
}
async function gPut(path, body, type, etag) {
  const h = { 'Content-Type': type };
  if (etag) h['If-Match'] = etag;
  const r = await gfetch(path, { method: 'PUT', headers: h, body });
  if (r.status === 412) { const e = new Error('Konflikt'); e.conflict = true; throw e; }
  if (!r.ok) throw new Error(`Upload-Fehler ${r.status}`);
  return r.json();
}
async function gDel(path) {
  const r = await gfetch(path, { method: 'DELETE' }, '');
  if (!r.ok && r.status !== 404) throw new Error(`Lösch-Fehler ${r.status}`);
}

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const Backend = DEMO ? {
  async getXlsx() { const b = localStorage.getItem('fn_demo_xlsx'); return b ? { etag: null, wb: XLSX.read(b, { type: 'base64' }) } : null; },
  async putXlsx(ab) { localStorage.setItem('fn_demo_xlsx', abToB64(ab)); },
  async getTrainings() { return loadJSON('fn_demo_tr', null); },
  async putTrainings(o) { saveJSON('fn_demo_tr', o); },
  async putPhoto() {}, async getPhoto() { return null; }, async deletePhoto() {},
} : {
  async getXlsx() { const f = await gGet(XLSX_NAME); return f ? { etag: f.etag, wb: XLSX.read(f.data, { type: 'array' }) } : null; },
  async putXlsx(ab, etag) { await gPut(XLSX_NAME, ab, XLSX_TYPE, etag); },
  async getTrainings() { const f = await gGet(TRAININGS_NAME); return f ? JSON.parse(new TextDecoder().decode(f.data)) : null; },
  async putTrainings(o) { await gPut(TRAININGS_NAME, JSON.stringify(o, null, 2), 'application/json'); },
  async putPhoto(n, blob) { await gPut(`${PHOTO_DIR}/${n}`, blob, 'image/jpeg'); },
  async getPhoto(n) { const f = await gGet(`${PHOTO_DIR}/${n}`); return f ? new Blob([f.data], { type: 'image/jpeg' }) : null; },
  async deletePhoto(n) { await gDel(`${PHOTO_DIR}/${n}`); },
};

function abToB64(ab) {
  const b = new Uint8Array(ab); let s = '';
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
  return btoa(s);
}

// =====================================================================
// Excel-Modell
// =====================================================================
function newWorkbook() {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, overviewSheet([]), OV);
  return wb;
}
const numOrNull = v => parseNum(v);

function parseWorkbook(wb) {
  const exercises = [];
  const ws = wb.Sheets[OV];
  if (ws) {
    for (const r of XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null }).slice(1)) {
      if (!r[0]) continue;
      exercises.push({
        id: String(r[0]), name: String(r[1] ?? ''), type: r[2] === 'Körpergewicht' ? 'bw' : 'weight',
        sheet: String(r[3] ?? ''), photo: r[4] ? String(r[4]) : '', created: toISODate(r[5]) || iso(new Date()),
        rmin: numOrNull(r[6]) ?? 0, rmax: numOrNull(r[7]) ?? 20,
      });
    }
  }
  const entries = {};
  for (const ex of exercises) entries[ex.id] = wb.Sheets[ex.sheet] ? readEntries(wb.Sheets[ex.sheet]) : [];
  return { exercises, entries, names: [...wb.SheetNames] };
}

function readEntries(ws) {
  const out = [];
  for (const r of XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null }).slice(1)) {
    const date = toISODate(r[0]);
    if (!date) continue;
    const isMax = String(r[2] ?? '').trim().toLowerCase() === 'max';
    const set = isMax ? 'Max' : parseInt(r[2], 10);
    if (!isMax && !(set > 0)) continue;
    out.push({ date, time: toTime(r[1]), set, weight: numOrNull(r[3]), reps: numOrNull(r[4]) });
  }
  return out;
}

function setDateFormat(ws, col, rows) {
  for (let r = 1; r <= rows; r++) {
    const c = ws[XLSX.utils.encode_cell({ r, c: col })];
    if (c && c.t === 'n') c.z = DATE_FMT;
  }
}
function overviewSheet(exs) {
  const aoa = [OV_HEAD, ...exs.map(e => [e.id, e.name, e.type === 'bw' ? 'Körpergewicht' : 'Gewicht', e.sheet, e.photo || '', isoToSerial(e.created), e.rmin, e.rmax])];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  setDateFormat(ws, 5, exs.length);
  ws['!cols'] = [{ wch: 14 }, { wch: 26 }, { wch: 14 }, { wch: 26 }, { wch: 24 }, { wch: 12 }, { wch: 8 }, { wch: 8 }];
  return ws;
}
function entriesSheet(rows) {
  const sorted = [...rows].sort((a, b) =>
    (a.date + (a.time || '')).localeCompare(b.date + (b.time || '')) ||
    (a.set === 'Max' ? -1 : b.set === 'Max' ? 1 : a.set - b.set));
  const aoa = [EX_HEAD, ...sorted.map(r => [isoToSerial(r.date), r.time || '', r.set, r.weight ?? null, r.reps ?? null])];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  setDateFormat(ws, 0, sorted.length);
  ws['!cols'] = [{ wch: 12 }, { wch: 8 }, { wch: 6 }, { wch: 10 }, { wch: 15 }];
  return ws;
}

function sanitizeSheet(n) {
  const s = String(n).replace(/[\\/?*[\]:]/g, '').replace(/^'+|'+$/g, '').trim();
  return (s || 'Übung').slice(0, 31);
}
function uniqueSheet(name, names, own) {
  const base = sanitizeSheet(name);
  const taken = new Set(names.filter(n => n !== own).map(n => n.toLowerCase()));
  taken.add(OV.toLowerCase());
  let s = base, i = 2;
  while (taken.has(s.toLowerCase())) { const suf = ` ${i++}`; s = base.slice(0, 31 - suf.length) + suf; }
  return s;
}

// Änderungen (Ops) auf das Modell anwenden. t = welche Blätter geändert wurden.
function applyOp(m, op, t) {
  const ex = op.id ? m.exercises.find(e => e.id === op.id) : null;
  switch (op.t) {
    case 'addEx': {
      if (m.exercises.some(e => e.id === op.ex.id)) break;
      const e = { ...op.ex, sheet: uniqueSheet(op.ex.name, m.names) };
      m.names.push(e.sheet); m.exercises.push(e); m.entries[e.id] = [];
      if (t) { t.ov = true; t.sheets.add(e.id); }
      break;
    }
    case 'updEx': {
      if (!ex) break;
      const p = op.patch;
      if (p.name != null && p.name !== ex.name) {
        const old = ex.sheet, ns = uniqueSheet(p.name, m.names, old);
        if (ns !== old) {
          m.names = m.names.filter(n => n !== old); m.names.push(ns); ex.sheet = ns;
          if (t) { t.removed.add(old); t.sheets.add(ex.id); }
        }
      }
      Object.assign(ex, { ...p, sheet: ex.sheet });
      if (t) t.ov = true;
      break;
    }
    case 'delEx': {
      if (!ex) break;
      m.exercises = m.exercises.filter(e => e !== ex);
      m.names = m.names.filter(n => n !== ex.sheet);
      delete m.entries[ex.id];
      if (t) { t.ov = true; t.removed.add(ex.sheet); t.sheets.delete(ex.id); }
      break;
    }
    case 'rows': {
      if (!ex) break;
      (m.entries[ex.id] ||= []).push(...op.rows);
      if (t) t.sheets.add(ex.id);
      break;
    }
  }
}

function commitToWorkbook(wb, m, t) {
  for (const n of t.removed) {
    if (!wb.Sheets[n] || m.exercises.some(e => e.sheet === n)) continue;
    delete wb.Sheets[n];
    wb.SheetNames = wb.SheetNames.filter(x => x !== n);
    if (wb.Workbook?.Sheets) wb.Workbook.Sheets = wb.Workbook.Sheets.filter(s => s.name !== n);
  }
  for (const id of t.sheets) {
    const ex = m.exercises.find(e => e.id === id);
    if (!ex) continue;
    if (!wb.Sheets[ex.sheet]) wb.SheetNames.push(ex.sheet);
    wb.Sheets[ex.sheet] = entriesSheet(m.entries[id] || []);
  }
  if (t.ov) {
    if (!wb.SheetNames.includes(OV)) wb.SheetNames.unshift(OV);
    wb.Sheets[OV] = overviewSheet(m.exercises);
  }
}

// =====================================================================
// Zustand
// =====================================================================
const state = {
  base: null,          // Modell aus der zuletzt geladenen Excel
  model: { exercises: [], entries: {}, names: [] },
  trainings: [],
  sync: 'idle', syncMsg: '',
};
const ui = { homeSearch: '', trSearch: '', pickSearch: '', picker: false, range: 'all' };
let form = null;     // Formularzustand (Übung/Training bearbeiten)
let single = null;   // „Einzelne Übung erfassen“ (nur im Speicher)
let cur = null;      // aktuell geöffnete Übung

function loadBase() {
  const b64 = localStorage.getItem(LS.wb);
  const wb = b64 ? XLSX.read(b64, { type: 'base64' }) : newWorkbook();
  state.base = parseWorkbook(wb);
}
function rebuildModel() {
  const m = structuredClone(state.base);
  for (const op of loadJSON(LS.ops, [])) applyOp(m, op, null);
  state.model = m;
}
function pushOp(op) {
  const ops = loadJSON(LS.ops, []);
  ops.push(op);
  saveJSON(LS.ops, ops);
  rebuildModel();
  scheduleSync();
}
function queuePhoto(a, n) {
  const q = loadJSON(LS.photoQ, []);
  q.push({ a, n });
  saveJSON(LS.photoQ, q);
}
function saveTrainings() {
  saveJSON(LS.trainings, state.trainings);
  localStorage.setItem(LS.trDirty, String(Date.now()));
  scheduleSync();
}
const draft = () => loadJSON(LS.draft, null);
const saveDraft = d => saveJSON(LS.draft, d);

const exById = id => state.model.exercises.find(e => e.id === id);
const trById = id => state.trainings.find(t => t.id === id);
const sortByName = list => [...list].sort((a, b) => a.name.localeCompare(b.name, 'de'));

// Einheiten einer Übung (gruppiert nach Datum + Uhrzeit)
function sessions(exId) {
  const map = new Map();
  for (const r of state.model.entries[exId] || []) {
    const k = `${r.date} ${r.time || ''}`;
    let s = map.get(k);
    if (!s) { s = { date: r.date, time: r.time || '', t: toTs(r.date, r.time), sets: [], max: null }; map.set(k, s); }
    if (r.set === 'Max') s.max = r.weight; else s.sets.push(r);
  }
  const arr = [...map.values()].sort((a, b) => a.t - b.t);
  arr.forEach(s => s.sets.sort((a, b) => a.set - b.set));
  return arr;
}
// Zuletzt eingetragene Werte je Satznummer
function lastSets(exId) {
  const ss = sessions(exId).filter(s => s.sets.length);
  if (!ss.length) return [];
  const n = Math.max(...ss[ss.length - 1].sets.map(r => r.set));
  const out = [];
  for (let i = 1; i <= n; i++) {
    let v = null;
    for (const s of ss) for (const r of s.sets) if (r.set === i) v = r;
    out.push(v ? { weight: v.weight, reps: v.reps } : null);
  }
  return out;
}
function lastMax(exId) {
  const ss = sessions(exId).filter(s => s.max != null);
  return ss.length ? ss[ss.length - 1].max : null;
}

// =====================================================================
// Synchronisation
// =====================================================================
let syncing = false, syncAgain = false, syncTimer = null, lastSync = 0;
function scheduleSync() { clearTimeout(syncTimer); syncTimer = setTimeout(() => sync(), 1500); updateSyncBadge(); }
function pendingCount() {
  return loadJSON(LS.ops, []).length + loadJSON(LS.photoQ, []).length + (localStorage.getItem(LS.trDirty) ? 1 : 0);
}

async function flushPhotos() {
  const q = loadJSON(LS.photoQ, []);
  while (q.length) {
    const it = q[0];
    if (it.a === 'put') { const b = await idb.get('photo:' + it.n); if (b) await Backend.putPhoto(it.n, b); }
    else { await Backend.deletePhoto(it.n); await idb.del('photo:' + it.n); }
    q.shift();
    saveJSON(LS.photoQ, q);
  }
}

async function sync(opts = {}) {
  if (!DEMO && !loadJSON(LS.tokens, null)) return;
  if (syncing) { syncAgain = true; return; }
  syncing = true; clearTimeout(syncTimer);
  setSync('sync');
  try {
    await flushPhotos();
    for (let attempt = 0; ; attempt++) {
      const ops = loadJSON(LS.ops, []);
      const srv = await Backend.getXlsx();
      const wb = srv?.wb || newWorkbook();
      if (ops.length || !srv) {
        const m = parseWorkbook(wb);
        const t = { ov: !srv, sheets: new Set(), removed: new Set() };
        ops.forEach(op => applyOp(m, op, t));
        commitToWorkbook(wb, m, t);
        const ab = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
        try { await Backend.putXlsx(ab, srv?.etag); }
        catch (e) { if (e.conflict && attempt < 3) continue; throw e; }
        saveJSON(LS.ops, loadJSON(LS.ops, []).slice(ops.length));
        localStorage.setItem(LS.wb, abToB64(ab));
      } else {
        localStorage.setItem(LS.wb, XLSX.write(wb, { type: 'base64', bookType: 'xlsx' }));
      }
      break;
    }
    loadBase();
    // Trainings
    const dirty = localStorage.getItem(LS.trDirty);
    if (dirty) {
      await Backend.putTrainings({ version: 1, trainings: state.trainings });
      if (localStorage.getItem(LS.trDirty) === dirty) localStorage.removeItem(LS.trDirty);
    } else {
      const o = await Backend.getTrainings();
      if (o && !localStorage.getItem(LS.trDirty)) { state.trainings = normalizeTrainings(o.trainings); saveJSON(LS.trainings, state.trainings); }
    }
    rebuildModel();
    lastSync = Date.now();
    setSync('ok');
  } catch (e) {
    if (e instanceof AuthError) {
      if (opts.allowSilent && !sessionStorage.getItem('fn_silent_tried')) {
        sessionStorage.setItem('fn_silent_tried', '1');
        syncing = false;
        return login(true);
      }
      setSync('login');
    } else if (!navigator.onLine || e instanceof TypeError) setSync('offline');
    else { console.error(e); setSync('error', e.message); }
  } finally {
    syncing = false;
    refreshView();
    if (syncAgain) { syncAgain = false; scheduleSync(); }
  }
}
function normalizeTrainings(list) {
  return (Array.isArray(list) ? list : []).map(t => ({
    id: String(t.id), name: String(t.name || 'Training'),
    exercises: Array.isArray(t.exercises) ? t.exercises.map(String) : [], lastOpened: t.lastOpened || {},
  }));
}
function setSync(s, msg = '') { state.sync = s; state.syncMsg = msg; updateSyncBadge(); }
function syncBadge() {
  const n = pendingCount();
  let cls = state.sync, label;
  if (DEMO) { label = 'Testmodus'; cls = 'demo'; }
  else if (state.sync === 'sync') label = '↻ Speichert…';
  else if (state.sync === 'offline') label = `Offline${n ? ` · ${n} ausstehend` : ''}`;
  else if (state.sync === 'error') label = '⚠ Fehler';
  else if (state.sync === 'login') label = '⚠ Anmelden';
  else if (n) label = `${n} ausstehend`;
  else label = '✓ Gespeichert';
  return `<button class="sync s-${cls}" data-act="${state.sync === 'login' ? 'login' : 'sync'}" title="${esc(state.syncMsg || 'Jetzt synchronisieren')}">${label}</button>`;
}
function updateSyncBadge() { const b = $('.sync'); if (b) b.outerHTML = syncBadge(); }
// Nach Sync neu zeichnen, ohne laufende Eingaben zu stören
function refreshView() {
  const a = document.activeElement;
  if (a && a.closest('#app') && /INPUT|TEXTAREA|SELECT/.test(a.tagName)) { updateSyncBadge(); return; }
  if (form) { updateSyncBadge(); return; }
  render();
}

// =====================================================================
// Fotos
// =====================================================================
const photoURLs = new Map();
function getPhotoURL(n) {
  if (!n) return Promise.resolve(null);
  if (!photoURLs.has(n)) {
    photoURLs.set(n, (async () => {
      let b = await idb.get('photo:' + n);
      if (!b && navigator.onLine) { try { b = await Backend.getPhoto(n); if (b) await idb.set('photo:' + n, b); } catch { /* später erneut */ } }
      if (!b) { photoURLs.delete(n); return null; }
      return URL.createObjectURL(b);
    })());
  }
  return photoURLs.get(n);
}
function loadPhotos(root = document) {
  $$('[data-photo]', root).forEach(el => {
    getPhotoURL(el.dataset.photo).then(u => { if (u) { el.style.backgroundImage = `url("${u}")`; el.classList.add('has-img'); } });
  });
}
function compressImage(file, max = 1280, q = 0.8) {
  return new Promise((res, rej) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      const s = Math.min(1, max / Math.max(img.naturalWidth, img.naturalHeight));
      const c = document.createElement('canvas');
      c.width = Math.round(img.naturalWidth * s); c.height = Math.round(img.naturalHeight * s);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      URL.revokeObjectURL(url);
      c.toBlob(b => b ? res(b) : rej(new Error('Bild konnte nicht verarbeitet werden')), 'image/jpeg', q);
    };
    img.onerror = () => { URL.revokeObjectURL(url); rej(new Error('Bild konnte nicht geladen werden')); };
    img.src = url;
  });
}

// =====================================================================
// Eingabe-Logik einer Übung
// =====================================================================
const newSet = () => ({ w: null, r: null, ok: false });
function newEntry(ex) { return { max: '', sets: Array.from({ length: Math.max(1, lastSets(ex.id).length) }, newSet) }; }

function setInfo(ex, entry, i) {
  const last = lastSets(ex.id);
  const ph = last[i] ?? [...last].reverse().find(Boolean) ?? null;
  const s = entry.sets[i];
  const wTyped = parseNum(s.w);
  const changed = wTyped != null || s.r != null || s.ok;
  return {
    ph, changed,
    weight: wTyped ?? ph?.weight ?? null,
    reps: s.r ?? ph?.reps ?? ex.rmin,
    ghostW: wTyped == null && !s.ok,
    ghostR: s.r == null && !s.ok,
  };
}
function maxUsed(ex, entry) { return parseNum(entry.max) ?? lastMax(ex.id); }
function pctText(ex, entry, weight) {
  const m = maxUsed(ex, entry);
  return (weight != null && m > 0) ? `${Math.round(weight / m * 100)} % vom Max` : '– % vom Max';
}
function entryRows(ex, entry, date, time) {
  const rows = [], errors = [];
  if (ex.type === 'weight') {
    const m = parseNum(entry.max);
    if (m != null) rows.push({ date, time, set: 'Max', weight: m, reps: null });
  }
  entry.sets.forEach((s, i) => {
    const inf = setInfo(ex, entry, i);
    if (!inf.changed) return;
    if (ex.type === 'weight' && inf.weight == null) { errors.push(`${ex.name}: Satz ${i + 1} hat kein Gewicht`); return; }
    rows.push({ date, time, set: i + 1, weight: ex.type === 'weight' ? inf.weight : null, reps: inf.reps });
  });
  return { rows, errors };
}
const entryChanged = (ex, entry) => !!entry && entryRows(ex, entry, '', '').rows.length + entryRows(ex, entry, '', '').errors.length > 0;

// =====================================================================
// Routing & Rendering
// =====================================================================
function route() {
  const h = location.hash.replace(/^#\/?/, '');
  const [path, qs] = h.split('?');
  return { parts: path.split('/').filter(Boolean), q: new URLSearchParams(qs || '') };
}
const go = h => { location.hash = h; };
let afterRender = [];

function render() {
  const app = $('#app');
  if (!DEMO && !loadJSON(LS.tokens, null)) { app.innerHTML = viewLogin(); return; }
  const { parts: p, q } = route();
  afterRender = [];
  let html;
  if (p[0] === 'tr' && p[1] === 'new') html = viewTrainingEdit(null);
  else if (p[0] === 'tr' && p[2] === 'edit') html = viewTrainingEdit(p[1]);
  else if (p[0] === 'tr' && p[2] === 'ex') html = viewExercise(p[3], p[1]);
  else if (p[0] === 'tr' && p[1]) html = viewTraining(p[1]);
  else if (p[0] === 'ex' && p[1] === 'new') html = viewExerciseEdit(null, q);
  else if (p[0] === 'ex' && p[2] === 'edit') html = viewExerciseEdit(p[1], q);
  else if (p[0] === 'ex' && p[1]) html = viewExercise(p[1], null);
  else html = viewHome();
  if (!/^(tr|ex)$/.test(p[0]) || !/edit|new/.test(p.join('/'))) form = null;
  app.innerHTML = html + (ui.picker ? viewPicker() : '');
  loadPhotos(app);
  afterRender.forEach(fn => fn());
}

function header(title, { back, right = '' } = {}) {
  return `<header class="top">
    ${back ? `<a class="icon-btn" href="${back}" aria-label="Zurück">‹</a>` : ''}
    <h1>${esc(title)}</h1>${right}${syncBadge()}
  </header>`;
}
const thumb = ex => `<span class="thumb" ${ex.photo ? `data-photo="${esc(ex.photo)}"` : ''}><span>${esc((ex.name[0] || '?').toUpperCase())}</span></span>`;
const exRow = (ex, href, right = '') =>
  `<a class="row" href="${href}">${thumb(ex)}<span class="row-name">${esc(ex.name)}${ex.type === 'bw' ? '<small class="tag">Körpergewicht</small>' : ''}</span>${right}<span class="chev">›</span></a>`;
const notFound = () => `${header('Nicht gefunden', { back: '#/' })}<main><p class="empty">Dieser Eintrag existiert nicht mehr.</p></main>`;

// ---------- Anmeldung
function viewLogin() {
  return `<main class="login">
    <div class="logo">🏋️</div>
    <h1>Hannes Pumper Notizbuch</h1>
    <p>Melde dich mit deinem Microsoft-Konto an. Deine Daten werden in deinem OneDrive im Ordner „${esc(FOLDER)}“ gespeichert.</p>
    <button class="btn primary" data-act="login">Mit Microsoft anmelden</button>
  </main>`;
}

// ---------- Startseite
function homeExList() {
  const q = ui.homeSearch.trim().toLowerCase();
  const list = sortByName(state.model.exercises).filter(e => e.name.toLowerCase().includes(q));
  if (!list.length) return `<p class="empty">${state.model.exercises.length ? 'Keine Übung gefunden.' : 'Noch keine Übungen.'}</p>`;
  return list.map(ex => exRow(ex, `#/ex/${ex.id}`)).join('');
}
function viewHome() {
  const d = draft();
  const dt = d && trById(d.trainingId);
  return `${header('Hannes Pumper Notizbuch')}
  <main>
    ${dt ? `<a class="banner" href="#/tr/${dt.id}"><b>Training „${esc(dt.name)}“ läuft</b><span>seit ${d.startTime} · fortsetzen ›</span></a>` : ''}
    <section>
      <h2>Trainings</h2>
      ${state.trainings.map(t => {
        const n = t.exercises.filter(exById).length;
        return `<a class="card" href="#/tr/${t.id}"><span class="card-title">${esc(t.name)}</span><span class="muted">${n} ${n === 1 ? 'Übung' : 'Übungen'}</span></a>`;
      }).join('') || '<p class="empty">Noch keine Trainings.</p>'}
      <a class="btn add" href="#/tr/new">+ Training hinzufügen</a>
    </section>
    <section>
      <h2>Übungen</h2>
      <input class="search" type="search" placeholder="Übung suchen…" data-bind="homeSearch" value="${esc(ui.homeSearch)}">
      <div id="exlist">${homeExList()}</div>
      <a class="btn add" href="#/ex/new">+ Übung hinzufügen</a>
    </section>
  </main>`;
}

// ---------- Training
function sessionExIds(t, d) {
  const ids = [...t.exercises];
  if (d && d.trainingId === t.id) d.added.forEach(x => { if (!ids.includes(x)) ids.push(x); });
  return ids.filter(exById).map((id, i) => ({ id, i, lo: t.lastOpened[id] || 0 }))
    .sort((a, b) => b.lo - a.lo || a.i - b.i).map(x => x.id);
}
function viewTraining(id) {
  const t = trById(id);
  if (!t) return notFound();
  const d = draft();
  const running = d && d.trainingId === id;
  const other = d && !running ? trById(d.trainingId) : null;
  const ids = sessionExIds(t, d);
  const rows = ids.map(exId => {
    const ex = exById(exId);
    const done = running && entryChanged(ex, d.ex[exId]);
    const extra = running && !t.exercises.includes(exId) ? '<small class="tag">neu</small>' : '';
    return exRow(ex, `#/tr/${id}/ex/${exId}`, `${extra}${done ? '<span class="check" title="bearbeitet">✓</span>' : ''}`);
  }).join('') || '<p class="empty">Diesem Training sind noch keine Übungen zugeordnet.</p>';
  let actions;
  if (running) {
    actions = `<button class="btn add" data-act="openPicker">+ Übung hinzufügen</button>
      <button class="btn primary" data-act="finish">Training beenden</button>
      <button class="btn danger-outline" data-act="abort">Abbrechen ohne Speichern</button>`;
  } else if (other) {
    actions = `<p class="hint">Es läuft bereits das Training „${esc(other.name)}“. <a href="#/tr/${other.id}">Dorthin wechseln</a></p>`;
  } else {
    actions = `<button class="btn primary" data-act="start">Training starten</button>`;
  }
  return `${header(t.name, { back: '#/', right: running ? '' : `<a class="icon-btn edit" href="#/tr/${id}/edit" aria-label="Bearbeiten" title="Bearbeiten">✎</a>` })}
  <main>
    ${running ? `<p class="pill">Training läuft seit ${d.startTime}</p>` : ''}
    <div class="list">${rows}</div>
    <div class="actions">${actions}</div>
  </main>`;
}

function viewPicker() {
  const d = draft();
  const t = d && trById(d.trainingId);
  if (!t) return '';
  const inSession = new Set(sessionExIds(t, d));
  const q = ui.pickSearch.trim().toLowerCase();
  const list = sortByName(state.model.exercises).filter(e => !inSession.has(e.id) && e.name.toLowerCase().includes(q));
  return `<div class="backdrop" data-act="closePicker"></div>
  <div class="sheet" role="dialog" aria-label="Übung hinzufügen">
    <div class="sheet-head"><h3>Übung hinzufügen</h3><button class="icon-btn" data-act="closePicker" aria-label="Schließen">✕</button></div>
    <input class="search" type="search" placeholder="Übung suchen…" data-bind="pickSearch" value="${esc(ui.pickSearch)}">
    <div id="picklist" class="sheet-list">${pickList(list)}</div>
    <a class="btn add" href="#/ex/new?session=1" data-act="closePickerNav">+ Neue Übung erstellen</a>
  </div>`;
}
const pickList = list => list.map(ex => `<button class="row" data-act="pick" data-id="${ex.id}">${thumb(ex)}<span class="row-name">${esc(ex.name)}</span><span class="chev">+</span></button>`).join('')
  || '<p class="empty">Keine weiteren Übungen.</p>';

// ---------- Training bearbeiten / neu
function trExList() {
  const q = ui.trSearch.trim().toLowerCase();
  const list = sortByName(state.model.exercises).filter(e => e.name.toLowerCase().includes(q));
  return list.map(ex => `<label class="row check-row">${thumb(ex)}<span class="row-name">${esc(ex.name)}</span>
      <input type="checkbox" data-bind="tex" value="${ex.id}" ${form.exercises.includes(ex.id) ? 'checked' : ''}></label>`).join('')
    || `<p class="empty">${state.model.exercises.length ? 'Keine Übung gefunden.' : 'Noch keine Übungen angelegt.'}</p>`;
}
function viewTrainingEdit(id) {
  const t = id ? trById(id) : null;
  if (id && !t) return notFound();
  if (form && form.key !== location.hash && form.parent?.key === location.hash) form = form.parent;
  if (!form || form.key !== location.hash) {
    form = { key: location.hash, kind: 'tr', id, name: t?.name || '', exercises: [...(t?.exercises || [])] };
    ui.trSearch = '';
  }
  const back = id ? `#/tr/${id}` : '#/';
  return `${header(id ? 'Training bearbeiten' : 'Neues Training', { back })}
  <main>
    <label class="field"><span>Name</span><input data-bind="f" data-k="name" value="${esc(form.name)}" placeholder="z. B. Push, Beine, Ganzkörper"></label>
    <h2>Übungen in diesem Training</h2>
    <input class="search" type="search" placeholder="Übung suchen…" data-bind="trSearch" value="${esc(ui.trSearch)}">
    <div id="trexlist">${trExList()}</div>
    <a class="btn add" href="#/ex/new?tr=${id || ''}&back=${encodeURIComponent(location.hash)}">+ Neue Übung erstellen</a>
    <div class="actions">
      <button class="btn primary" data-act="saveTr">Speichern</button>
      <a class="btn" href="${back}">Abbrechen</a>
      ${id ? '<button class="btn danger-outline" data-act="delTr">Training löschen</button>' : ''}
    </div>
  </main>`;
}

// ---------- Übung bearbeiten / neu
function viewExerciseEdit(id, q) {
  const ex = id ? exById(id) : null;
  if (id && !ex) return notFound();
  if (!form || form.key !== location.hash) {
    const trPre = q.get('tr');
    const parent = form && form.kind === 'tr' && form.key === q.get('back') ? form : null;
    form = {
      parent,
      key: location.hash, kind: 'ex', id, name: ex?.name || '', type: ex?.type || 'weight',
      rmin: ex?.rmin ?? 0, rmax: ex?.rmax ?? 20, photo: ex?.photo || '', blob: null, preview: null, removePhoto: false,
      trainings: ex ? state.trainings.filter(t => t.exercises.includes(id)).map(t => t.id) : (trPre ? [trPre] : []),
      session: q.has('session'), back: q.get('back') || '',
    };
  }
  const f = form;
  const back = f.back || (f.session ? `#/tr/${draft()?.trainingId}` : id ? `#/ex/${id}` : '#/');
  const photoStyle = f.preview ? `style="background-image:url('${f.preview}')"` : '';
  const showPhoto = f.preview || (f.photo && !f.removePhoto);
  return `${header(id ? 'Übung bearbeiten' : 'Neue Übung', { back })}
  <main class="form">
    <label class="field"><span>Name</span><input data-bind="f" data-k="name" value="${esc(f.name)}" placeholder="z. B. Bankdrücken"></label>
    <div class="field"><span>Typ</span>
      ${id ? `<p class="static">${f.type === 'bw' ? 'Körpergewicht (nur Wiederholungen)' : 'Gewicht'} <small class="muted">· nicht änderbar</small></p>` : `
      <div class="seg">
        <label><input type="radio" name="type" value="weight" data-bind="f" data-k="type" ${f.type === 'weight' ? 'checked' : ''}><span>Gewicht</span></label>
        <label><input type="radio" name="type" value="bw" data-bind="f" data-k="type" ${f.type === 'bw' ? 'checked' : ''}><span>Körpergewicht</span></label>
      </div>`}
    </div>
    <div class="field"><span>Foto</span>
      <div class="photo-edit">
        <div class="photo-lg ${showPhoto ? '' : 'empty'}" ${!f.preview && showPhoto ? `data-photo="${esc(f.photo)}"` : ''} ${photoStyle}>${showPhoto ? '' : 'Kein Foto'}</div>
        <div class="photo-btns">
          <label class="btn">📷 Foto aufnehmen<input type="file" accept="image/*" capture="environment" data-bind="photo" hidden></label>
          <label class="btn">🖼️ Bild wählen<input type="file" accept="image/*" data-bind="photo" hidden></label>
          ${showPhoto ? '<button class="btn danger-outline" data-act="removePhoto">Foto entfernen</button>' : ''}
        </div>
      </div>
    </div>
    <div class="field"><span>Bereich Wiederholungen (Schieberegler)</span>
      <div class="two"><label>von <input type="number" inputmode="numeric" min="0" data-bind="f" data-k="rmin" value="${esc(f.rmin)}"></label>
      <label>bis <input type="number" inputmode="numeric" min="1" data-bind="f" data-k="rmax" value="${esc(f.rmax)}"></label></div>
    </div>
    ${state.trainings.length ? `<div class="field"><span>In Trainings</span>
      ${state.trainings.map(t => `<label class="row check-row"><span class="row-name">${esc(t.name)}</span><input type="checkbox" data-bind="ftr" value="${t.id}" ${f.trainings.includes(t.id) ? 'checked' : ''}></label>`).join('')}
    </div>` : ''}
    <div class="actions">
      <button class="btn primary" data-act="saveEx">Speichern</button>
      <a class="btn" href="${back}">Abbrechen</a>
      ${id ? '<button class="btn danger-outline" data-act="delEx">Übung löschen</button>' : ''}
    </div>
  </main>`;
}

// ---------- Übung ansehen / erfassen
function setCard(ex, entry, i, editable) {
  const s = entry.sets[i];
  const inf = setInfo(ex, entry, i);
  return `<div class="set" data-i="${i}">
    <div class="set-head"><strong>Satz ${i + 1}</strong>
      ${editable && inf.ph ? `<button class="chip ${s.ok ? 'on' : ''}" data-act="same" data-i="${i}">${s.ok ? '✓ ' : ''}wie letztes Mal</button>` : ''}
      ${editable ? `<button class="icon-btn small" data-act="delSet" data-i="${i}" aria-label="Satz ${i + 1} entfernen">✕</button>` : ''}
    </div>
    ${ex.type === 'weight' ? `<div class="weight-row">
      <label class="field inline"><span>Gewicht (kg)</span>
        <input inputmode="decimal" autocomplete="off" class="${s.ok ? 'confirmed' : ''}" data-bind="w" data-i="${i}" value="${esc(s.w ?? '')}"
          placeholder="${inf.ph?.weight != null ? fmtNum(inf.ph.weight) : ''}" ${editable ? '' : 'disabled'}></label>
      <span class="pct" data-pct="${i}">${pctText(ex, entry, inf.weight)}</span>
    </div>` : ''}
    <div class="reps-row">
      <span class="muted">Wiederholungen</span>
      ${editable ? `<button class="step" data-act="rep" data-d="-1" data-i="${i}" aria-label="weniger">−</button>` : ''}
      <output data-rv="${i}" class="${inf.ghostR ? 'ghost' : ''}">${inf.reps}</output>
      ${editable ? `<button class="step" data-act="rep" data-d="1" data-i="${i}" aria-label="mehr">+</button>` : ''}
    </div>
    <input type="range" min="${ex.rmin}" max="${ex.rmax}" step="1" value="${inf.reps}" class="${inf.ghostR ? 'ghost' : ''}" data-bind="r" data-i="${i}" ${editable ? '' : 'disabled'} aria-label="Wiederholungen Satz ${i + 1}">
    <div class="range-scale"><span>${ex.rmin}</span><span>${ex.rmax}</span></div>
  </div>`;
}
const setsHTML = () => cur.entry.sets.map((_, i) => setCard(cur.ex, cur.entry, i, cur.mode !== 'view')).join('')
  || '<p class="empty">Keine Sätze.</p>';

function viewExercise(exId, trId) {
  const ex = exById(exId);
  if (!ex) return notFound();
  const d = draft();
  let mode = 'view', entry;
  if (trId && d && d.trainingId === trId) {
    mode = 'training';
    if (!d.ex[exId]) { d.ex[exId] = newEntry(ex); saveDraft(d); }
    entry = d.ex[exId];
  } else if (!trId && single && single.exId === exId) {
    mode = 'single'; entry = single.entry;
  } else {
    entry = newEntry(ex);
  }
  cur = { ex, entry, mode, trId };
  const editable = mode !== 'view';
  const back = trId ? `#/tr/${trId}` : '#/';
  const editHref = `#/ex/${exId}/edit?back=${encodeURIComponent(location.hash)}`;
  const lm = lastMax(exId);
  afterRender.push(drawCharts);
  return `${header(ex.name, { back, right: `<a class="icon-btn edit" href="${editHref}" aria-label="Bearbeiten" title="Bearbeiten">✎</a>` })}
  <main class="exercise ${editable ? 'editing' : 'viewing'}">
    ${ex.photo ? `<div class="photo-lg" data-photo="${esc(ex.photo)}"></div>` : ''}
    ${mode === 'training' ? `<p class="pill">Training läuft · Werte werden beim Beenden gespeichert</p>` : ''}
    ${mode === 'single' ? `<p class="pill">Einzelne Übung erfassen</p>` : ''}
    ${ex.type === 'weight' ? `<div class="max-row card-flat">
      <label class="field inline"><span>Max-Gewicht (kg)</span>
        <input inputmode="decimal" autocomplete="off" data-bind="max" value="${esc(entry.max ?? '')}" placeholder="${lm != null ? fmtNum(lm) : '–'}" ${editable ? '' : 'disabled'}></label>
    </div>` : ''}
    <div id="sets">${setsHTML()}</div>
    ${editable ? '<button class="btn add" data-act="addSet">+ Satz hinzufügen</button>' : ''}
    <div class="actions">
      ${mode === 'view' && !trId ? '<button class="btn primary" data-act="startSingle">Einzelne Übung erfassen</button>' : ''}
      ${mode === 'view' && trId ? '<p class="hint">Starte das Training, um Werte einzutragen.</p>' : ''}
      ${mode === 'single' ? '<button class="btn primary" data-act="saveSingle">Speichern</button><button class="btn" data-act="cancelSingle">Abbrechen</button>' : ''}
      ${mode === 'training' ? `<a class="btn primary" href="${back}">Zurück zum Training</a>` : ''}
    </div>
    <section class="charts">
      <div class="ranges" role="group" aria-label="Zeitraum">
        ${[['3m', '3 Monate'], ['6m', '6 Monate'], ['1y', '1 Jahr'], ['2y', '2 Jahre'], ['all', 'Gesamt']]
          .map(([k, l]) => `<button class="chip ${ui.range === k ? 'on' : ''}" data-act="range" data-r="${k}">${l}</button>`).join('')}
      </div>
      <div class="chart" id="chart1"></div>
      <div class="chart" id="chart2"></div>
    </section>
  </main>`;
}

// Teil-Updates innerhalb einer Satzkarte (Fokus bleibt erhalten)
function updateSetUI(i) {
  const card = $(`.set[data-i="${i}"]`);
  if (!card) return;
  const s = cur.entry.sets[i], inf = setInfo(cur.ex, cur.entry, i);
  const pct = $(`[data-pct="${i}"]`, card); if (pct) pct.textContent = pctText(cur.ex, cur.entry, inf.weight);
  const out = $(`[data-rv="${i}"]`, card); out.textContent = inf.reps; out.classList.toggle('ghost', inf.ghostR);
  const rng = $('input[type=range]', card); rng.value = inf.reps; rng.classList.toggle('ghost', inf.ghostR);
  const w = $('input[data-bind=w]', card); if (w) w.classList.toggle('confirmed', s.ok);
  const chip = $('.chip', card); if (chip) { chip.classList.toggle('on', s.ok); chip.textContent = (s.ok ? '✓ ' : '') + 'wie letztes Mal'; }
}
function persistEntry() { if (cur?.mode === 'training') { const d = draft(); if (d) { d.ex[cur.ex.id] = cur.entry; saveDraft(d); } } }
function rerenderSets() { $('#sets').innerHTML = setsHTML(); }

// =====================================================================
// Diagramme
// =====================================================================
function rangeFrom(ex, allPts) {
  const now = Date.now();
  const months = { '3m': 3, '6m': 6, '1y': 12, '2y': 24 }[ui.range];
  if (months) { const d = new Date(); d.setMonth(d.getMonth() - months); return d.getTime(); }
  return Math.min(toTs(ex.created), ...allPts.map(p => p.t), now - 864e5);
}
function chartData(ex) {
  const ss = sessions(ex.id), withSets = ss.filter(s => s.sets.length);
  if (ex.type === 'weight') {
    return [
      { title: 'Gewichtsverlauf', unit: 'kg', series: [
        { name: 'Maximalgewicht', cls: 's1', step: true, points: ss.filter(s => s.max != null).map(s => ({ t: s.t, v: s.max })) },
        { name: 'Schwerstes Satzgewicht', cls: 's2', points: withSets.map(s => ({ t: s.t, v: Math.max(...s.sets.map(r => r.weight ?? 0)) })) },
      ] },
      { title: 'Insgesamt bewegtes Gewicht pro Training', unit: 'kg', series: [
        { name: 'Bewegtes Gewicht', cls: 's1', points: withSets.map(s => ({ t: s.t, v: s.sets.reduce((a, r) => a + (r.weight ?? 0) * (r.reps ?? 0), 0) })) },
      ] },
    ];
  }
  return [
    { title: 'Maximale Wiederholungen in einem Satz', unit: 'Wdh.', series: [
      { name: 'Max. Wiederholungen', cls: 's1', points: withSets.map(s => ({ t: s.t, v: Math.max(...s.sets.map(r => r.reps ?? 0)) })) },
    ] },
    { title: 'Wiederholungen gesamt pro Training', unit: 'Wdh.', series: [
      { name: 'Wiederholungen gesamt', cls: 's1', points: withSets.map(s => ({ t: s.t, v: s.sets.reduce((a, r) => a + (r.reps ?? 0), 0) })) },
    ] },
  ];
}
function drawCharts() {
  if (!cur) return;
  const charts = chartData(cur.ex);
  const all = charts.flatMap(c => c.series.flatMap(s => s.points));
  const from = rangeFrom(cur.ex, all), to = Date.now();
  charts.forEach((c, i) => { const el = $(`#chart${i + 1}`); if (el) drawChart(el, c, from, to); });
}
function niceTicks(max) {
  const raw = max / 4, mag = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map(f => f * mag).find(s => s >= raw);
  const top = Math.ceil(max / step) * step;
  const ticks = []; for (let v = 0; v <= top + 1e-9; v += step) ticks.push(v);
  return { ticks, top };
}
function rangePts(s, from, to) {
  let p = s.points.filter(x => x.t >= from && x.t <= to);
  if (s.step) {
    const before = s.points.filter(x => x.t < from).pop();
    if (before) p = [{ t: from, v: before.v, ghost: true }, ...p];
    if (p.length) p = [...p, { t: to, v: p[p.length - 1].v, ghost: true }];
  }
  return p;
}
function valueAt(s, t) {
  if (s.step) { const p = s.points.filter(x => x.t <= t).pop(); return p ? p.v : null; }
  const p = s.points.find(x => x.t === t); return p ? p.v : null;
}
function drawChart(el, c, from, to) {
  const W = Math.max(280, el.clientWidth), H = 210, m = { l: 44, r: 14, t: 16, b: 26 };
  const iw = W - m.l - m.r, ih = H - m.t - m.b;
  const ser = c.series.map(s => ({ ...s, pts: rangePts(s, from, to) }));
  const real = ser.flatMap(s => s.pts.filter(p => !p.ghost));
  const legend = ser.length > 1 ? `<div class="legend">${ser.map(s => `<span><i class="sw ${s.cls}"></i>${esc(s.name)}</span>`).join('')}</div>` : '';
  const head = `<div class="chart-head"><h3>${esc(c.title)}</h3>${legend}</div>`;
  if (!real.length) { el.innerHTML = `${head}<div class="chart-empty">Noch keine Daten in diesem Zeitraum</div>`; return; }
  const vmax = Math.max(1, ...ser.flatMap(s => s.pts.map(p => p.v)));
  const { ticks, top } = niceTicks(vmax);
  const x = t => m.l + (to === from ? iw / 2 : (t - from) / (to - from) * iw);
  const y = v => m.t + ih - (v / top) * ih;
  let svg = `<svg viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" role="img" aria-label="${esc(c.title)}">`;
  for (const v of ticks) svg += `<line class="grid" x1="${m.l}" x2="${W - m.r}" y1="${y(v)}" y2="${y(v)}"/><text class="tick" x="${m.l - 6}" y="${y(v) + 4}" text-anchor="end">${fmtNum(v)}</text>`;
  const nX = W < 420 ? 3 : 5;
  for (let i = 0; i < nX; i++) {
    const t = from + (to - from) * (i / (nX - 1));
    svg += `<text class="tick" x="${x(t)}" y="${H - 6}" text-anchor="${i === 0 ? 'start' : i === nX - 1 ? 'end' : 'middle'}">${fmtDateShort(t)}</text>`;
  }
  for (const s of ser) {
    if (!s.pts.length) continue;
    let d = '';
    s.pts.forEach((p, i) => {
      const X = x(p.t).toFixed(1), Y = y(p.v).toFixed(1);
      d += i === 0 ? `M${X},${Y}` : s.step ? `H${X}V${Y}` : `L${X},${Y}`;
    });
    svg += `<path class="line ${s.cls}" d="${d}"/>`;
    for (const p of s.pts.filter(p => !p.ghost)) svg += `<circle class="dot ${s.cls}" cx="${x(p.t)}" cy="${y(p.v)}" r="4"/>`;
  }
  svg += `<line class="cross" x1="0" x2="0" y1="${m.t}" y2="${m.t + ih}" visibility="hidden"/>`;
  svg += `<rect class="hit" x="${m.l - 10}" y="0" width="${iw + 20}" height="${H}"/></svg>`;
  el.innerHTML = `${head}<div class="plot">${svg}<div class="tip" hidden></div></div>`;

  const plot = $('.plot', el), tip = $('.tip', plot), cross = $('.cross', plot), hit = $('.hit', plot), svgEl = $('svg', plot);
  const times = [...new Set(real.map(p => p.t))].sort((a, b) => a - b);
  const show = ev => {
    const r = svgEl.getBoundingClientRect();
    const px = (ev.clientX - r.left) * (W / r.width);
    let best = times[0];
    for (const t of times) if (Math.abs(x(t) - px) < Math.abs(x(best) - px)) best = t;
    const X = x(best);
    cross.setAttribute('x1', X); cross.setAttribute('x2', X); cross.setAttribute('visibility', 'visible');
    tip.innerHTML = `<div class="tip-date">${fmtDate(best)} · ${hhmm(new Date(best))}</div>` +
      ser.map(s => { const v = valueAt(s, best); return v == null ? '' : `<div><i class="sw ${s.cls}"></i>${esc(s.name)}: <b>${fmtNum(v)} ${c.unit}</b></div>`; }).join('');
    tip.hidden = false;
    const left = X / W * r.width;
    tip.style.left = `${Math.min(Math.max(left, 90), r.width - 90)}px`;
  };
  hit.addEventListener('pointermove', show);
  hit.addEventListener('pointerdown', show);
  hit.addEventListener('pointerleave', () => { tip.hidden = true; cross.setAttribute('visibility', 'hidden'); });
}

// =====================================================================
// Aktionen
// =====================================================================
const ACTIONS = {
  login: () => login(false),
  sync: () => sync(),

  // Training
  start() {
    const { parts } = route();
    const now = new Date();
    saveDraft({ trainingId: parts[1], start: now.getTime(), startTime: hhmm(now), added: [], ex: {} });
    render();
  },
  abort() {
    if (!confirm('Training abbrechen? Alle Eingaben dieses Trainings werden verworfen, es wird nichts gespeichert.')) return;
    localStorage.removeItem(LS.draft);
    toast('Training abgebrochen');
    go('#/');
  },
  finish() {
    const d = draft(); if (!d) return;
    const t = trById(d.trainingId);
    const now = new Date(), date = iso(now), time = hhmm(now);
    const ops = [], errs = [];
    for (const [exId, entry] of Object.entries(d.ex)) {
      const ex = exById(exId); if (!ex) continue;
      const { rows, errors } = entryRows(ex, entry, date, time);
      errs.push(...errors);
      if (rows.length) ops.push({ t: 'rows', id: exId, rows });
    }
    if (errs.length) { alert('Bitte prüfen:\n\n' + errs.join('\n')); return; }
    if (!ops.length && !confirm('Es wurden keine Werte geändert. Training trotzdem beenden?')) return;
    const added = d.added.filter(x => t && !t.exercises.includes(x) && exById(x));
    if (added.length && confirm(`Neu hinzugefügte Übungen dauerhaft ins Training „${t.name}“ übernehmen?\n\n${added.map(x => '• ' + exById(x).name).join('\n')}`)) {
      t.exercises.push(...added); saveTrainings();
    }
    localStorage.removeItem(LS.draft);
    ops.forEach(pushOp);
    toast(ops.length ? 'Training gespeichert' : 'Training beendet');
    go('#/');
    sync();
  },
  openPicker() { ui.picker = true; ui.pickSearch = ''; render(); },
  closePicker() { ui.picker = false; render(); },
  closePickerNav(el) { ui.picker = false; go(el.getAttribute('href').slice(1)); },
  pick(el) {
    const d = draft(); if (!d) return;
    if (!d.added.includes(el.dataset.id)) d.added.push(el.dataset.id);
    saveDraft(d); ui.picker = false; render();
  },

  // Sätze
  addSet() { cur.entry.sets.push(newSet()); persistEntry(); rerenderSets(); },
  delSet(el) { cur.entry.sets.splice(+el.dataset.i, 1); persistEntry(); rerenderSets(); },
  same(el) {
    const s = cur.entry.sets[+el.dataset.i];
    s.ok = !s.ok; if (s.ok) { s.w = null; s.r = null; }
    persistEntry(); rerenderSets();
  },
  rep(el) {
    const i = +el.dataset.i, s = cur.entry.sets[i], inf = setInfo(cur.ex, cur.entry, i);
    s.r = Math.min(cur.ex.rmax, Math.max(cur.ex.rmin, inf.reps + +el.dataset.d));
    s.ok = false; persistEntry(); updateSetUI(i);
  },
  range(el) { ui.range = el.dataset.r; $$('.ranges .chip').forEach(c => c.classList.toggle('on', c === el)); drawCharts(); },

  // Einzelne Übung
  startSingle() { single = { exId: cur.ex.id, entry: newEntry(cur.ex) }; render(); },
  cancelSingle() { single = null; render(); },
  saveSingle() {
    const now = new Date();
    const { rows, errors } = entryRows(cur.ex, single.entry, iso(now), hhmm(now));
    if (errors.length) { alert('Bitte prüfen:\n\n' + errors.join('\n')); return; }
    single = null;
    if (!rows.length) { toast('Keine Änderungen – nichts gespeichert'); render(); return; }
    pushOp({ t: 'rows', id: cur.ex.id, rows });
    toast('Gespeichert');
    render();
  },

  // Übung speichern / löschen
  async saveEx() {
    const f = form;
    const name = f.name.trim();
    if (!name) return alert('Bitte einen Namen eingeben.');
    if (state.model.exercises.some(e => e.id !== f.id && e.name.trim().toLowerCase() === name.toLowerCase())) return alert('Es gibt bereits eine Übung mit diesem Namen.');
    const rmin = parseInt(f.rmin, 10), rmax = parseInt(f.rmax, 10);
    if (!(rmin >= 0) || !(rmax > rmin)) return alert('Bitte einen gültigen Bereich für die Wiederholungen angeben („bis“ muss größer als „von“ sein).');
    const id = f.id || uid();
    let photo = f.photo;
    if (f.blob) {
      const n = `${id}_${Date.now()}.jpg`;
      await idb.set('photo:' + n, f.blob);
      queuePhoto('put', n);
      if (f.photo) queuePhoto('del', f.photo);
      photo = n;
    } else if (f.removePhoto && f.photo) { queuePhoto('del', f.photo); photo = ''; }
    if (f.id) pushOp({ t: 'updEx', id, patch: { name, photo, rmin, rmax } });
    else pushOp({ t: 'addEx', ex: { id, name, type: f.type, photo, created: iso(new Date()), rmin, rmax } });
    let changed = false;
    for (const t of state.trainings) {
      const has = t.exercises.includes(id), want = f.trainings.includes(t.id);
      if (want && !has) { t.exercises.push(id); changed = true; }
      if (!want && has) { t.exercises = t.exercises.filter(x => x !== id); changed = true; }
    }
    if (changed) saveTrainings();
    let target = f.back || `#/ex/${id}`;
    if (f.session) {
      const d = draft();
      if (d) { if (!d.added.includes(id)) d.added.push(id); saveDraft(d); target = `#/tr/${d.trainingId}`; }
    }
    // Aus „Training bearbeiten“ heraus angelegt: dort gleich anhaken
    form = f.parent || null;
    if (form && form.kind === 'tr' && !f.id && !form.exercises.includes(id)) form.exercises.push(id);
    toast('Übung gespeichert');
    if (location.hash === target) render(); else go(target);
  },
  delEx() {
    const ex = exById(form.id);
    if (!confirm(`„${ex.name}“ wirklich löschen?\n\nDas Excel-Blatt mit allen Einträgen und das Foto werden ebenfalls gelöscht. Das kann nicht rückgängig gemacht werden (nur über den OneDrive-Versionsverlauf).`)) return;
    pushOp({ t: 'delEx', id: ex.id });
    if (ex.photo) queuePhoto('del', ex.photo);
    let changed = false;
    for (const t of state.trainings) if (t.exercises.includes(ex.id)) { t.exercises = t.exercises.filter(x => x !== ex.id); changed = true; }
    if (changed) saveTrainings();
    const d = draft();
    if (d) { d.added = d.added.filter(x => x !== ex.id); delete d.ex[ex.id]; saveDraft(d); }
    form = null;
    toast('Übung gelöscht');
    go('#/');
  },
  removePhoto() { form.blob = null; form.preview = null; form.removePhoto = true; render(); },

  // Training speichern / löschen
  saveTr() {
    const name = form.name.trim();
    if (!name) return alert('Bitte einen Namen eingeben.');
    let id = form.id;
    if (id) { const t = trById(id); t.name = name; t.exercises = [...form.exercises]; }
    else { id = uid(); state.trainings.push({ id, name, exercises: [...form.exercises], lastOpened: {} }); }
    saveTrainings();
    form = null;
    toast('Training gespeichert');
    go(`#/tr/${id}`);
  },
  delTr() {
    const t = trById(form.id);
    if (draft()?.trainingId === t.id) return alert('Dieses Training läuft gerade. Bitte erst beenden oder abbrechen.');
    if (!confirm(`Training „${t.name}“ löschen?\n\nDie Übungen und ihre Daten bleiben erhalten.`)) return;
    state.trainings = state.trainings.filter(x => x !== t);
    saveTrainings();
    form = null;
    toast('Training gelöscht');
    go('#/');
  },
};

const BIND = {
  homeSearch(el) { ui.homeSearch = el.value; $('#exlist').innerHTML = homeExList(); loadPhotos($('#exlist')); },
  trSearch(el) { ui.trSearch = el.value; $('#trexlist').innerHTML = trExList(); loadPhotos($('#trexlist')); },
  pickSearch(el) {
    ui.pickSearch = el.value; const d = draft(); const t = trById(d.trainingId); const inS = new Set(sessionExIds(t, d));
    const q = el.value.trim().toLowerCase();
    $('#picklist').innerHTML = pickList(sortByName(state.model.exercises).filter(e => !inS.has(e.id) && e.name.toLowerCase().includes(q)));
    loadPhotos($('#picklist'));
  },
  f(el) { form[el.dataset.k] = el.value; },
  ftr(el) { form.trainings = el.checked ? [...new Set([...form.trainings, el.value])] : form.trainings.filter(x => x !== el.value); },
  tex(el) { form.exercises = el.checked ? [...new Set([...form.exercises, el.value])] : form.exercises.filter(x => x !== el.value); },
  async photo(el) {
    const file = el.files && el.files[0];
    if (!file) return;
    try {
      const blob = await compressImage(file);
      form.blob = blob; form.removePhoto = false;
      if (form.preview) URL.revokeObjectURL(form.preview);
      form.preview = URL.createObjectURL(blob);
      render();
    } catch (e) { alert(e.message); }
  },
  w(el) { const i = +el.dataset.i; const s = cur.entry.sets[i]; s.w = el.value; s.ok = false; persistEntry(); updateSetUI(i); },
  r(el) { const i = +el.dataset.i; const s = cur.entry.sets[i]; s.r = +el.value; s.ok = false; persistEntry(); updateSetUI(i); },
  max(el) { cur.entry.max = el.value; persistEntry(); cur.entry.sets.forEach((_, i) => updateSetUI(i)); },
};

document.addEventListener('click', e => {
  const el = e.target.closest('[data-act]');
  if (!el) return;
  const fn = ACTIONS[el.dataset.act];
  if (!fn) return;
  e.preventDefault();
  fn(el, e);
});
const onBind = e => { const el = e.target; const b = el.dataset && el.dataset.bind; if (b && BIND[b]) BIND[b](el, e); };
document.addEventListener('input', e => { if (e.target.type !== 'file') onBind(e); });
document.addEventListener('change', e => {
  if (e.target.type === 'file' || e.target.type === 'checkbox' || e.target.type === 'radio') onBind(e);
  if (e.target.dataset.bind === 'f' && e.target.type === 'radio') render();
});

window.addEventListener('hashchange', () => {
  const { parts: p } = route();
  // „zuletzt geöffnet“ für die Sortierung im Training merken
  if (p[0] === 'tr' && p[2] === 'ex') {
    const t = trById(p[1]);
    if (t) { t.lastOpened[p[3]] = Date.now(); saveTrainings(); }
  }
  if (single && !(p[0] === 'ex' && p[1] === single.exId && !p[2])) single = null;
  ui.picker = false;
  window.scrollTo(0, 0);
  render();
});
let resizeT;
window.addEventListener('resize', () => { clearTimeout(resizeT); resizeT = setTimeout(() => { if ($('#chart1')) drawCharts(); }, 150); });
window.addEventListener('online', () => sync());
window.addEventListener('offline', () => setSync('offline'));
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && Date.now() - lastSync > 60e3) sync(); });

// =====================================================================
// Start
// =====================================================================
async function init() {
  if (typeof XLSX === 'undefined') {
    $('#app').innerHTML = `<main class="login"><h1>Hannes Pumper Notizbuch</h1><p>Die Excel-Bibliothek konnte nicht geladen werden. Bitte die App einmal mit Internetverbindung öffnen.</p></main>`;
    return;
  }
  state.trainings = normalizeTrainings(loadJSON(LS.trainings, []));
  loadBase();
  rebuildModel();
  if (!DEMO) { try { await handleRedirect(); } catch (e) { toast('Anmeldung fehlgeschlagen: ' + e.message); } }
  render();
  if (DEMO || loadJSON(LS.tokens, null)) sync({ allowSilent: true });
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => {});
}
init();
