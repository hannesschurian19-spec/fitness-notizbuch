'use strict';
/* Hannes Pumper Notizbuch – Fitness-Tracker
   Daten liegen im App-Speicher des Handys (Excel-Arbeitsmappe als base64, Fotos in IndexedDB).
   „In OneDrive speichern“ exportiert Fitness.xlsx über das Teilen-Menü, „Aus OneDrive laden“ stellt sie wieder her. */

// =====================================================================
// Konstanten
// =====================================================================
const FILE_NAME = 'Fitness.xlsx';
const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

const LS = {
  wb: 'fn_wb',               // Arbeitsmappe (base64)
  trainings: 'fn_trainings',
  draft: 'fn_draft',         // laufendes Training
  dirty: 'fn_dirty',         // Änderungen seit dem letzten Export
  lastExport: 'fn_last_export',
  feedback: 'fn_feedback',   // Feedback-Einträge
  chart: 'fn_chart',         // gewähltes Diagramm (a/b)
};

const OV = 'Übungen';
const TR_SHEET = 'Trainings';
const FB_SHEET = 'Feedback';
const SINGLE = 'Einzeln';    // Trainingsname für „Einzelne Übung erfassen“
const OV_HEAD = ['ID', 'Name', 'Typ', 'Blatt', 'Foto', 'Erstellt', 'Wdh von', 'Wdh bis', 'Sätze'];
const EX_HEAD = ['Datum', 'Uhrzeit', 'Satz', 'Gewicht', 'Wiederholungen', 'Training', 'Drop'];
const FB_HEAD = ['Datum', 'Uhrzeit', 'Seite', 'Überschrift', 'Beschreibung'];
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
        rmin: numOrNull(r[6]) ?? 0, rmax: numOrNull(r[7]) ?? 20, sets: numOrNull(r[8]) ?? 0,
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
    const drop = isMax ? 0 : (parseInt(r[6], 10) > 0 ? parseInt(r[6], 10) : 0); // Dropsatz-Nummer (0 = normaler Satz)
    out.push({ date, time: toTime(r[1]), set, weight: numOrNull(r[3]), reps: numOrNull(r[4]), tr: r[5] != null ? String(r[5]).trim() : '', drop });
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
  const aoa = [OV_HEAD, ...exs.map(e => [e.id, e.name, e.type === 'bw' ? 'Körpergewicht' : 'Gewicht', e.sheet, e.photo || '', isoToSerial(e.created), e.rmin, e.rmax, e.sets > 0 ? e.sets : null])];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  setDateFormat(ws, 5, exs.length);
  ws['!cols'] = [{ wch: 14 }, { wch: 26 }, { wch: 14 }, { wch: 26 }, { wch: 24 }, { wch: 12 }, { wch: 8 }, { wch: 8 }, { wch: 7 }];
  return ws;
}
function entriesSheet(rows) {
  const sorted = [...rows].sort((a, b) =>
    (a.date + (a.time || '')).localeCompare(b.date + (b.time || '')) ||
    (a.set === 'Max' ? -1 : b.set === 'Max' ? 1 : a.set - b.set || (a.drop || 0) - (b.drop || 0)));
  const aoa = [EX_HEAD, ...sorted.map(r => [isoToSerial(r.date), r.time || '', r.set, r.weight ?? null, r.reps ?? null, r.tr || null, r.drop || null])];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  setDateFormat(ws, 0, sorted.length);
  ws['!cols'] = [{ wch: 12 }, { wch: 8 }, { wch: 6 }, { wch: 10 }, { wch: 15 }, { wch: 18 }, { wch: 6 }];
  return ws;
}

function sanitizeSheet(n) {
  const s = String(n).replace(/[\\/?*[\]:]/g, '').replace(/^'+|'+$/g, '').trim();
  return (s || 'Übung').slice(0, 31);
}
function uniqueSheet(name, names, own) {
  const base = sanitizeSheet(name);
  const taken = new Set(names.filter(n => n !== own).map(n => n.toLowerCase()));
  taken.add(OV.toLowerCase()); taken.add(TR_SHEET.toLowerCase()); taken.add(FB_SHEET.toLowerCase());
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
    case 'setMax': { // Max-Zeile einer Einheit setzen (vorhandene am selben Zeitpunkt ersetzen)
      if (!ex) break;
      const list = (m.entries[ex.id] ||= []);
      const r = list.find(x => x.set === 'Max' && x.date === op.date && (x.time || '') === (op.time || ''));
      if (r) r.weight = op.weight;
      else list.push({ date: op.date, time: op.time, set: 'Max', weight: op.weight, reps: null, tr: op.tr || '' });
      if (t) t.sheets.add(ex.id);
      break;
    }
    case 'renTr': { // Training umbenannt: Namen in allen Übungsblättern mitändern
      for (const e of m.exercises) {
        let hit = false;
        for (const r of m.entries[e.id] || []) if (r.tr === op.from) { r.tr = op.to; hit = true; }
        if (hit && t) t.sheets.add(e.id);
      }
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
};
const ui = { homeSearch: '', trSearch: '', pickSearch: '', picker: false, exportPrompt: false, range: 'all',
  chart: localStorage.getItem(LS.chart) === 'b' ? 'b' : 'a', chartTr: '', chartKey: null, fbFrom: null, grpPick: null };
let form = null;     // Formularzustand (Übung/Training bearbeiten)
let single = null;   // „Einzelne Übung erfassen“ (nur im Speicher)
let cur = null;      // aktuell geöffnete Übung

function loadBase() {
  const b64 = localStorage.getItem(LS.wb);
  const wb = b64 ? XLSX.read(b64, { type: 'base64' }) : newWorkbook();
  state.base = parseWorkbook(wb);
}
function rebuildModel() { state.model = structuredClone(state.base); }
// Änderungen sofort in die gespeicherte Arbeitsmappe schreiben
function commitOps(ops) {
  const b64 = localStorage.getItem(LS.wb);
  const wb = b64 ? XLSX.read(b64, { type: 'base64' }) : newWorkbook();
  const m = parseWorkbook(wb);
  const t = { ov: !b64, sheets: new Set(), removed: new Set() };
  ops.forEach(op => applyOp(m, op, t));
  commitToWorkbook(wb, m, t);
  try { localStorage.setItem(LS.wb, XLSX.write(wb, { type: 'base64', bookType: 'xlsx' })); }
  catch (e) { alert('Speichern fehlgeschlagen (Speicher voll?): ' + e.message); return; }
  loadBase(); rebuildModel(); markDirty();
}
const pushOp = op => commitOps([op]);
function saveTrainings() { saveJSON(LS.trainings, state.trainings); markDirty(); }
function markDirty() { localStorage.setItem(LS.dirty, '1'); updateSaveBadge(); }
const draft = () => loadJSON(LS.draft, null);
const saveDraft = d => saveJSON(LS.draft, d);

const exById = id => state.model.exercises.find(e => e.id === id);
const trById = id => state.trainings.find(t => t.id === id);
const sortByName = list => [...list].sort((a, b) => a.name.localeCompare(b.name, 'de'));

// Einheiten einer Übung (gruppiert nach Datum + Uhrzeit); tr = nur Sätze aus diesem Training
function sessions(exId, tr = null) {
  const map = new Map();
  for (const r of state.model.entries[exId] || []) {
    const k = `${r.date} ${r.time || ''}`;
    let s = map.get(k);
    if (!s) { s = { date: r.date, time: r.time || '', t: toTs(r.date, r.time), sets: [], drops: [], max: null, tr: r.tr || '' }; map.set(k, s); }
    if (r.set === 'Max') s.max = r.weight;
    else if (tr == null || (r.tr || '') === tr) { (r.drop ? s.drops : s.sets).push(r); s.tr = r.tr || ''; }
  }
  const arr = [...map.values()].sort((a, b) => a.t - b.t);
  arr.forEach(s => { s.sets.sort((a, b) => a.set - b.set); s.drops.sort((a, b) => a.set - b.set || a.drop - b.drop); });
  return arr;
}
// Trainings, in denen eine Übung schon Einträge hat
function exTrainings(exId) {
  return [...new Set((state.model.entries[exId] || []).filter(r => r.set !== 'Max' && r.tr).map(r => r.tr))];
}
// Zuletzt eingetragene Werte je Satznummer – bevorzugt aus demselben Training
function lastSets(exId, tr = null) {
  if (tr) { const own = lastSetsOf(exId, tr); if (own.length) return own; }
  return lastSetsOf(exId, null);
}
function lastSetsOf(exId, tr) {
  const ss = sessions(exId, tr).filter(s => s.sets.length);
  if (!ss.length) return [];
  const n = Math.max(...ss[ss.length - 1].sets.map(r => r.set));
  const out = [];
  for (let i = 1; i <= n; i++) {
    let v = null, vs = null;
    for (const s of ss) for (const r of s.sets) if (r.set === i) { v = r; vs = s; }
    out.push(v ? { weight: v.weight, reps: v.reps, drops: vs.drops.filter(x => x.set === i).map(x => ({ weight: x.weight, reps: x.reps })) } : null);
  }
  return out;
}
function lastMax(exId) {
  const ss = sessions(exId).filter(s => s.max != null);
  return ss.length ? ss[ss.length - 1].max : null;
}
// Max-Gewicht nachziehen: liegt ein Satz über dem damals gültigen Max, wird das Max angehoben
function maxFixOps() {
  const ops = [];
  for (const ex of state.model.exercises) {
    if (ex.type !== 'weight') continue;
    let curMax = null;
    for (const s of sessions(ex.id)) {
      if (s.max != null) curMax = s.max;
      const best = s.sets.length ? Math.max(...s.sets.map(r => r.weight ?? 0)) : 0;
      if (best > 0 && (curMax == null || best > curMax)) {
        ops.push({ t: 'setMax', id: ex.id, date: s.date, time: s.time, weight: best, tr: s.tr });
        curMax = best;
      }
    }
  }
  return ops;
}
function runMaxFix() { const ops = maxFixOps(); if (ops.length) commitOps(ops); return ops.length; }

// =====================================================================
// Speichern in OneDrive (Export) und Laden (Import) über das Teilen-Menü
// =====================================================================
function normalizeTrainings(list) {
  return (Array.isArray(list) ? list : []).map(t => ({
    id: String(t.id), name: String(t.name || 'Training'), desc: String(t.desc || ''),
    exercises: Array.isArray(t.exercises) ? t.exercises.map(String) : [],
    sets: t.sets && typeof t.sets === 'object' ? { ...t.sets } : {}, // Satzanzahl je Übung in diesem Training
    pyr: t.pyr && typeof t.pyr === 'object' ? { ...t.pyr } : {},     // Pyramide je Übung: { w: kg je Satz, r: Wdh. je Satz }
    groups: Array.isArray(t.groups) ? t.groups.filter(g => g && Array.isArray(g.ex) && g.ex.length > 1).map(g => ({ id: String(g.id || uid()), ex: g.ex.map(String) })) : [],
  }));
}
const signed = v => (v > 0 ? '+' : '') + String(v);
function trainingsSheet() {
  const nm = id => exById(id)?.name;
  const aoa = [['ID', 'Name', 'Übungs-IDs', 'Übungen', 'Beschreibung', 'Sätze', 'Pyramide', 'Supersätze'],
    ...state.trainings.map(t => [t.id, t.name, t.exercises.join(','), t.exercises.map(nm).filter(Boolean).join(', '), t.desc || '',
      Object.entries(t.sets || {}).filter(([id, n]) => exById(id) && n > 0).map(([id, n]) => `${nm(id)}=${n}`).join(', '),
      Object.entries(t.pyr || {}).filter(([id]) => exById(id)).map(([id, p]) => `${nm(id)}=${signed(p.w)}/${signed(p.r)}`).join(', '),
      (t.groups || []).map(g => g.ex.map(nm).filter(Boolean)).filter(l => l.length > 1).map(l => l.join(' + ')).join('; ')])];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [{ wch: 14 }, { wch: 22 }, { wch: 30 }, { wch: 50 }, { wch: 40 }, { wch: 50 }, { wch: 40 }, { wch: 50 }];
  return ws;
}
const findEx = (name, exercises) => exercises.find(e => e.name.trim().toLowerCase() === String(name).trim().toLowerCase());
// „Name=Wert, Name=Wert“ -> [[exId, 'Wert'], ...] (Namen dürfen selbst Kommas enthalten)
function parseNameList(s, exercises) {
  const out = [];
  let buf = '';
  for (const part of String(s ?? '').split(',')) {
    buf = buf ? `${buf},${part}` : part;
    const k = buf.lastIndexOf('=');
    if (k < 0) continue;
    const ex = findEx(buf.slice(0, k), exercises);
    if (ex) out.push([ex.id, buf.slice(k + 1).trim()]);
    buf = '';
  }
  return out;
}
// „Kniebeugen LH=4, Bankdrücken LH=3“ -> { exId: 4, ... }
function parseSetList(s, exercises) {
  const out = {};
  for (const [id, v] of parseNameList(s, exercises)) { const n = parseInt(v, 10); if (n > 0) out[id] = n; }
  return out;
}
// „Kniebeugen LH=+5/-2“ -> { exId: { w: 5, r: -2 } }
function parsePyrList(s, exercises) {
  const out = {};
  for (const [id, v] of parseNameList(s, exercises)) {
    const [w, r] = v.split('/');
    out[id] = { w: parseNum(w) ?? 0, r: parseInt(r, 10) || 0 };
  }
  return out;
}
// „A + B + C; D + E“ -> [{ id, ex: [idA, idB, idC] }, ...]
function parseGroupList(s, exercises) {
  return String(s ?? '').split(';').map(gs => {
    const ids = []; let buf = '';
    for (const part of gs.split('+')) {
      buf = buf ? `${buf}+${part}` : part;
      const ex = findEx(buf, exercises);
      if (ex) { ids.push(ex.id); buf = ''; }
    }
    return ids;
  }).filter(l => l.length > 1).map(ex => ({ id: uid(), ex }));
}
function feedbackSheet(list) {
  const rows = [...list].sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time));
  const ws = XLSX.utils.aoa_to_sheet([FB_HEAD, ...rows.map(f => [isoToSerial(f.date), f.time, f.page, f.title, f.text || ''])]);
  setDateFormat(ws, 0, rows.length);
  ws['!cols'] = [{ wch: 12 }, { wch: 8 }, { wch: 30 }, { wch: 30 }, { wch: 80 }];
  return ws;
}
function dropSheet(wb, name) {
  delete wb.Sheets[name];
  wb.SheetNames = wb.SheetNames.filter(n => n !== name);
  if (wb.Workbook?.Sheets) wb.Workbook.Sheets = wb.Workbook.Sheets.filter(s => s.name !== name);
}
// Muss synchron bis zum share()-Aufruf laufen, sonst blockiert iOS das Teilen-Menü
function exportExcel() {
  const b64 = localStorage.getItem(LS.wb);
  const wb = b64 ? XLSX.read(b64, { type: 'base64' }) : newWorkbook();
  if (!wb.SheetNames.includes(TR_SHEET)) wb.SheetNames.splice(1, 0, TR_SHEET);
  wb.Sheets[TR_SHEET] = trainingsSheet();
  const fb = feedbackList();
  if (fb.length) {
    if (!wb.SheetNames.includes(FB_SHEET)) wb.SheetNames.splice(2, 0, FB_SHEET);
    wb.Sheets[FB_SHEET] = feedbackSheet(fb);
  }
  const ab = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  const file = new File([ab], FILE_NAME, { type: XLSX_TYPE });
  const done = () => {
    localStorage.removeItem(LS.dirty);
    localStorage.setItem(LS.lastExport, String(Date.now()));
    ui.exportPrompt = false;
    toast('Excel gespeichert');
    render();
  };
  if (navigator.canShare && navigator.canShare({ files: [file] }) && matchMedia('(pointer: coarse)').matches) {
    navigator.share({ files: [file] }).then(done).catch(e => { if (e.name !== 'AbortError') alert('Teilen fehlgeschlagen: ' + e.message); });
  } else {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(file); a.download = FILE_NAME;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
    done();
  }
}
async function importExcel(file) {
  let wb;
  try { wb = XLSX.read(await file.arrayBuffer(), { type: 'array' }); }
  catch { alert('Die Datei konnte nicht gelesen werden.'); return; }
  if (!wb.Sheets[OV]) { alert(`Das ist keine gültige Fitness-Datei (Blatt „${OV}“ fehlt).`); return; }
  const m = parseWorkbook(wb);
  let trs = [];
  if (wb.Sheets[TR_SHEET]) {
    trs = XLSX.utils.sheet_to_json(wb.Sheets[TR_SHEET], { header: 1, raw: true, defval: null }).slice(1)
      .filter(r => r[0]).map(r => ({ id: String(r[0]), name: String(r[1] ?? 'Training'), exercises: String(r[2] ?? '').split(',').map(s => s.trim()).filter(Boolean),
        desc: String(r[4] ?? ''), sets: parseSetList(r[5], m.exercises), pyr: parsePyrList(r[6], m.exercises), groups: parseGroupList(r[7], m.exercises) }));
  }
  let fbs = [];
  if (wb.Sheets[FB_SHEET]) {
    fbs = XLSX.utils.sheet_to_json(wb.Sheets[FB_SHEET], { header: 1, raw: true, defval: null }).slice(1)
      .filter(r => r[3] != null && String(r[3]).trim())
      .map(r => ({ id: uid(), date: toISODate(r[0]) || iso(new Date()), time: toTime(r[1]), page: String(r[2] ?? ''), title: String(r[3]).trim(), text: String(r[4] ?? '') }));
  }
  const entries = Object.values(m.entries).reduce((a, l) => a + l.length, 0);
  if (!confirm(`Daten aus „${file.name}“ laden?\n\n${m.exercises.length} Übungen, ${trs.length} Trainings, ${entries} Einträge${fbs.length ? `, ${fbs.length} Feedback` : ''}.\n\nDie aktuellen Daten auf diesem Handy werden dadurch ersetzt.`)) return;
  dropSheet(wb, TR_SHEET); dropSheet(wb, FB_SHEET);
  localStorage.setItem(LS.wb, XLSX.write(wb, { type: 'base64', bookType: 'xlsx' }));
  state.trainings = normalizeTrainings(trs);
  saveJSON(LS.trainings, state.trainings);
  saveJSON(LS.feedback, fbs);
  localStorage.removeItem(LS.draft);
  localStorage.removeItem(LS.dirty);
  single = null;
  loadBase(); rebuildModel();
  runMaxFix();
  toast('Daten geladen');
  if (location.hash && location.hash !== '#/') go('#/'); else render();
}
function lastExportText() {
  const t = +localStorage.getItem(LS.lastExport);
  if (!t) return 'Noch nie in OneDrive gespeichert.';
  const days = Math.floor((Date.now() - t) / 864e5);
  return `Zuletzt gespeichert: ${fmtDate(t)}, ${hhmm(new Date(t))} Uhr${days >= 1 ? ` (vor ${days} ${days === 1 ? 'Tag' : 'Tagen'})` : ''}`;
}
function saveBadge() {
  const dirty = !!localStorage.getItem(LS.dirty);
  return dirty
    ? '<button class="sync s-warn" data-act="export" title="Nicht gesichert – tippen, um in OneDrive zu speichern" aria-label="Nicht gesichert, in OneDrive speichern">✕</button>'
    : '<button class="sync s-ok" data-act="export" title="Alles in OneDrive gesichert" aria-label="Gesichert">✓</button>';
}

// =====================================================================
// Feedback (nur auf dem Handy, beim Export als Blatt „Feedback“ in der Excel)
// =====================================================================
let fbForm = null;
const feedbackList = () => loadJSON(LS.feedback, []);
function saveFeedback(list) { saveJSON(LS.feedback, list); markDirty(); }
// Lesbarer Name der aktuellen Seite
function pageLabel() {
  const { parts: p } = route();
  const exN = id => exById(id)?.name || '?', trN = id => trById(id)?.name || '?';
  if (p[0] === 'tr' && p[1] === 'new') return 'Neues Training';
  if (p[0] === 'tr' && p[2] === 'edit') return `Training bearbeiten „${trN(p[1])}“`;
  if (p[0] === 'tr' && p[2] === 'ex') return `Übung „${exN(p[3])}“ (Training „${trN(p[1])}“)`;
  if (p[0] === 'tr' && p[2] === 'g') return `Supersatz (Training „${trN(p[1])}“)`;
  if (p[0] === 'tr' && p[1]) return `Training „${trN(p[1])}“`;
  if (p[0] === 'ex' && p[1] === 'new') return 'Neue Übung';
  if (p[0] === 'ex' && p[2] === 'edit') return `Übung bearbeiten „${exN(p[1])}“`;
  if (p[0] === 'ex' && p[1]) return `Übung „${exN(p[1])}“`;
  return 'Startseite';
}
function viewFeedbackList() {
  const list = feedbackList().sort((a, b) => (b.date + b.time).localeCompare(a.date + a.time));
  return `${header('Feedback', { back: ui.fbFrom?.hash || '#/', fb: false })}
  <main>
    <a class="btn add" href="#/fb/new">+ Feedback hinzufügen</a>
    <div class="list fb-list">
      ${list.map(f => swipeWrap(`<a class="row fb-row" href="#/fb/${f.id}"><span class="row-name fb-text"><b>${esc(f.title)}</b>
        <small class="muted">${fmtDate(toTs(f.date, f.time))}, ${esc(f.time)} · ${esc(f.page)}</small></span><span class="chev">›</span></a>`, 'fb', `data-id="${f.id}"`)).join('')
        || '<p class="empty">Noch kein Feedback. Neue Einträge landen beim Speichern in OneDrive im Blatt „Feedback“.</p>'}
    </div>
  </main>`;
}
function viewFeedbackEdit(id) {
  const f = id ? feedbackList().find(x => x.id === id) : null;
  if (id && !f) return notFound();
  if (!fbForm || fbForm.key !== location.hash) {
    fbForm = { key: location.hash, id, title: f?.title || '', text: f?.text || '', page: f?.page || ui.fbFrom?.page || 'Startseite' };
  }
  const when = f ? `${fmtDate(toTs(f.date, f.time))}, ${f.time}` : 'jetzt';
  return `${header(id ? 'Feedback bearbeiten' : 'Neues Feedback', { back: '#/fb', fb: false })}
  <main class="form">
    <p class="muted fb-meta">Seite: <b>${esc(fbForm.page)}</b> · ${esc(when)}</p>
    <label class="field"><span>Überschrift</span><input data-bind="fb" data-k="title" value="${esc(fbForm.title)}" placeholder="z. B. Satz-Knopf zu klein"></label>
    <label class="field"><span>Beschreibung</span><textarea data-bind="fb" data-k="text" rows="6" placeholder="Was ist dir aufgefallen, was wünschst du dir?">${esc(fbForm.text)}</textarea></label>
    <div class="actions">
      <button class="btn primary" data-act="saveFb">Speichern</button>
      <a class="btn" href="#/fb">Abbrechen</a>
      ${id ? '<button class="btn danger-outline" data-act="delFb">Feedback löschen</button>' : ''}
    </div>
  </main>`;
}
function updateSaveBadge() { const b = $('.sync'); if (b) b.outerHTML = saveBadge(); }

// =====================================================================
// Fotos
// =====================================================================
const photoURLs = new Map();
function getPhotoURL(n) {
  if (!n) return Promise.resolve(null);
  if (!photoURLs.has(n)) {
    photoURLs.set(n, (async () => {
      let b = await idb.get('photo:' + n);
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
// Galerie: beliebig viele Fotos & Videos je Übung (nur auf dem Gerät, IndexedDB)
//   'gal:<ÜbungsID>' = [{ n, kind: 'image'|'video', t }], Datei unter 'photo:<n>'
// =====================================================================
const galCache = new Map();
function galList(exId) {
  if (!galCache.has(exId)) {
    galCache.set(exId, (async () => {
      let list = (await idb.get('gal:' + exId)) || [];
      const ex = exById(exId);
      // altes Einzelfoto in die Galerie übernehmen
      if (ex?.photo && !list.some(m => m.n === ex.photo)) {
        list = [{ n: ex.photo, kind: 'image', t: Date.now() }, ...list];
        await idb.set('gal:' + exId, list);
      }
      return list;
    })());
  }
  return galCache.get(exId);
}
async function galSave(exId, list) { galCache.set(exId, Promise.resolve(list)); await idb.set('gal:' + exId, list); }
function forgetMedia(n) {
  const p = photoURLs.get(n);
  if (p) p.then(u => u && URL.revokeObjectURL(u));
  photoURLs.delete(n);
  idb.del('photo:' + n);
}
async function discardGallery(exId) {
  const list = await galList(exId);
  list.forEach(m => forgetMedia(m.n));
  galCache.delete(exId);
  await idb.del('gal:' + exId);
}
const editsEx = exId => form && form.kind === 'ex' && (form.id || form.newId) === exId;
const curTitle = exId => editsEx(exId) ? form.photo : (exById(exId)?.photo || '');
function setTitle(exId, n) {
  if (editsEx(exId)) form.photo = n;
  const ex = exById(exId);
  if (ex && ex.photo !== n) pushOp({ t: 'updEx', id: exId, patch: { photo: n } });
}
const isVideoFile = f => /^video\//.test(f.type) || /\.(mov|mp4|m4v|webm|3gp)$/i.test(f.name || '');
async function addMedia(exId, files) {
  const list = [...await galList(exId)];
  let firstImg = null, failed = 0;
  for (const file of files) {
    const vid = isVideoFile(file);
    try {
      const blob = vid ? file : await compressImage(file, 1600, 0.82);
      const ext = vid ? ((file.name || '').split('.').pop() || 'mp4').toLowerCase() : 'jpg';
      const n = `${exId}_${Date.now()}_${Math.random().toString(36).slice(2, 6)}.${ext}`;
      await idb.set('photo:' + n, blob);
      list.push({ n, kind: vid ? 'video' : 'image', t: Date.now() });
      if (!vid && !firstImg) firstImg = n;
    } catch (e) { failed++; }
  }
  await galSave(exId, list);
  if (firstImg && !curTitle(exId)) setTitle(exId, firstImg);
  if (failed) alert(`${failed} Datei(en) konnten nicht gespeichert werden.`);
  return list.length;
}

function galSection(exId) {
  afterRender.push(() => fillGallery(exId));
  return `<section class="gallery card-flat">
    <div class="gal-head"><h3>Fotos &amp; Videos</h3><span class="muted" id="galcount"></span></div>
    <div class="gal-grid" id="gal" data-ex="${exId}"></div>
    <p class="hint gal-hint">Tippe ein Foto an, um es als Übungsbild zu wählen.</p>
    <div class="photo-btns">
      <label class="btn">📷 Aufnehmen<input type="file" accept="image/*,video/*" capture="environment" data-bind="media" data-ex="${exId}" hidden></label>
      <label class="btn">⬆️ Hochladen<input type="file" accept="image/*,video/*" multiple data-bind="media" data-ex="${exId}" hidden></label>
    </div>
  </section>`;
}
async function fillGallery(exId) {
  const el = $('#gal');
  if (!el || el.dataset.ex !== exId) return;
  const list = await galList(exId);
  const title = curTitle(exId);
  el.innerHTML = list.length ? list.map((m, i) => `<button class="gal-item ${m.n === title ? 'is-title' : ''}" data-act="openMedia" data-ex="${exId}" data-i="${i}" aria-label="${m.kind === 'video' ? 'Video' : 'Foto'} ${i + 1} öffnen">
      ${m.kind === 'video' ? `<video data-vid="${esc(m.n)}" muted playsinline preload="metadata"></video><span class="gal-play">▶</span>` : `<span class="gal-img" data-photo="${esc(m.n)}"></span>`}
      ${m.n === title ? '<span class="gal-star" title="Übungsbild">★</span>' : ''}
    </button>`).join('') : '<p class="muted gal-empty">Noch keine Fotos oder Videos.</p>';
  const c = $('#galcount'); if (c) c.textContent = list.length ? String(list.length) : '';
  const h = $('.gal-hint'); if (h) h.hidden = !list.some(m => m.kind === 'image');
  loadPhotos(el);
  $$('[data-vid]', el).forEach(v => getPhotoURL(v.dataset.vid).then(u => { if (u) v.src = u + '#t=0.1'; }));
}

// Vollbild-Ansicht (eigener Container, bleibt bei render() erhalten)
let viewer = null; // { exId, i }
async function renderViewer() {
  let host = $('#viewer');
  if (!viewer) { if (host) host.remove(); document.body.classList.remove('viewer-open'); return; }
  const list = await galList(viewer.exId);
  if (!list.length) { viewer = null; return renderViewer(); }
  viewer.i = (viewer.i + list.length) % list.length;
  const m = list[viewer.i];
  const url = await getPhotoURL(m.n);
  const isTitle = m.n === curTitle(viewer.exId);
  if (!host) {
    host = document.createElement('div');
    host.id = 'viewer'; host.className = 'viewer';
    host.setAttribute('role', 'dialog'); host.setAttribute('aria-label', 'Galerie');
    document.body.appendChild(host);
  }
  document.body.classList.add('viewer-open');
  host.innerHTML = `<div class="viewer-top"><span>${viewer.i + 1} / ${list.length}</span><button class="icon-btn" data-act="closeMedia" aria-label="Schließen">✕</button></div>
    <div class="viewer-media">
      ${!url ? '<p class="muted">Datei nicht gefunden.</p>' : m.kind === 'video' ? `<video src="${url}" controls playsinline></video>` : `<img src="${url}" alt="">`}
      ${list.length > 1 ? '<button class="viewer-nav prev" data-act="navMedia" data-d="-1" aria-label="Vorheriges">‹</button><button class="viewer-nav next" data-act="navMedia" data-d="1" aria-label="Nächstes">›</button>' : ''}
    </div>
    <div class="viewer-bar">
      ${m.kind === 'image' ? (isTitle ? '<span class="viewer-tag">★ Übungsbild</span>' : '<button class="btn primary" data-act="titleMedia">★ Als Übungsbild</button>') : ''}
      <button class="btn danger-outline" data-act="delMedia">Löschen</button>
    </div>`;
}
// Wischen im Vollbild
let swipeX = null;
document.addEventListener('touchstart', e => { swipeX = viewer && e.touches.length === 1 && !e.target.closest('video') ? e.touches[0].clientX : null; }, { passive: true });
document.addEventListener('touchend', e => {
  if (swipeX == null || !viewer) return;
  const dx = e.changedTouches[0].clientX - swipeX; swipeX = null;
  if (Math.abs(dx) > 50) { viewer.i += dx < 0 ? 1 : -1; renderViewer(); }
});
document.addEventListener('keydown', e => {
  if (!viewer) return;
  if (e.key === 'Escape') { viewer = null; renderViewer(); }
  if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') { viewer.i += e.key === 'ArrowRight' ? 1 : -1; renderViewer(); }
});

// =====================================================================
// Eingabe-Logik einer Übung
// =====================================================================
// w/r = eingetragen, ok = „wie letztes Mal“, g = grauer Vorschlag (vom Satz darüber übernommen)
// drops = Dropsätze direkt nach dem Satz: [{ w, r }] (leer = grauer Vorschlag)
const newSet = () => ({ w: null, r: null, ok: false });
const newDrop = () => ({ w: null, r: null });
const DROP_FACTOR = 0.8; // Vorschlag für einen Drop: 20 % leichter
const dropWeight = w => { const v = Math.round(w * DROP_FACTOR / 2.5) * 2.5; return v > 0 ? v : Math.round(w * DROP_FACTOR * 2) / 2; };
const clampReps = (ex, v) => Math.max(0, v);
// eingetippte Wiederholungen: leer/ungültig = kein Eintrag (grauer Vorschlag gilt)
const toReps = v => { const n = parseInt(String(v).trim(), 10); return n >= 0 ? n : null; };
// Pyramiden-Einstellung der Übung im Training dieser Eingabe (null = normal)
const pyrOf = (ex, entry) => (entry?.trId && trById(entry.trId)?.pyr?.[ex.id]) || null;
// Name des Trainings, zu dem eine Eingabe gehört (null = Einzelerfassung)
const entryTr = entry => entry?.trId ? (trById(entry.trId)?.name ?? null) : null;
// Satzanzahl: im Training die dort zuletzt verwendete, sonst die der Übung, sonst aus den Einträgen
function defaultSetCount(ex, trId) {
  const n = trId ? trById(trId)?.sets?.[ex.id] : 0;
  if (n > 0) return n;
  return ex.sets > 0 ? ex.sets : Math.max(1, lastSets(ex.id, trId ? trById(trId)?.name : null).length);
}
function newEntry(ex, trId = null) {
  const last = lastSets(ex.id, trId ? trById(trId)?.name : null);
  // Dropsätze vom letzten Mal wieder anlegen (Werte als graue Vorschläge)
  const sets = Array.from({ length: defaultSetCount(ex, trId) }, (_, i) => {
    const s = newSet();
    if (ex.type === 'weight' && last[i]?.drops?.length) s.drops = last[i].drops.map(newDrop);
    return s;
  });
  return { max: '', trId, sets };
}
// Neuer Satz übernimmt die Werte des Satzes darüber (fest bleibt fest, grau bleibt grau),
// bei Pyramide eine Stufe weiter; Dropsätze werden mit übernommen
function addSetTo(c) {
  const { ex, entry } = c, sets = entry.sets, n = sets.length;
  const s = newSet();
  if (n) {
    const inf = setInfo(ex, entry, n - 1), py = pyrOf(ex, entry);
    const vals = { weight: inf.weight, reps: inf.reps };
    if (py) { vals.weight = vals.weight != null ? Math.max(0, vals.weight + py.w) : null; vals.reps = clampReps(ex, vals.reps + py.r); }
    if (inf.changed) { s.w = ex.type === 'weight' && vals.weight != null ? fmtNum(vals.weight) : null; s.r = vals.reps; }
    else s.g = vals;
    if (sets[n - 1].drops?.length) s.drops = sets[n - 1].drops.map(newDrop);
  }
  sets.push(s);
}
// Graue Vorschläge festhalten, bevor sich Satznummern verschieben (sonst „wandern“ die Werte vom letzten Mal)
function pinGhosts(c) {
  const { ex, entry } = c;
  const pins = entry.sets.map((s, i) => {
    const inf = setInfo(ex, entry, i);
    return { g: s.g || (inf.ph ? { weight: inf.weight, reps: inf.reps } : null), drops: (s.drops || []).map((_, k) => { const di = dropInfo(ex, entry, i, k); return { weight: di.weight, reps: di.reps }; }) };
  });
  entry.sets.forEach((s, i) => { if (pins[i].g) s.g = pins[i].g; (s.drops || []).forEach((d, k) => { d.g = pins[i].drops[k]; }); });
}
// Satz an Position pos einfügen (übernimmt die Werte des Satzes darüber wie „+ Satz“)
function insertSetAt(c, pos) {
  pinGhosts(c);
  const sets = c.entry.sets;
  const tmp = { ex: c.ex, entry: { ...c.entry, sets: sets.slice(0, pos) } };
  addSetTo(tmp);
  sets.splice(pos, 0, tmp.entry.sets[pos]);
}
function moveSet(c, from, to) {
  const sets = c.entry.sets;
  if (from === to || from >= sets.length) return;
  pinGhosts(c);
  sets.splice(Math.min(to, sets.length - 1), 0, sets.splice(from, 1)[0]);
}
function setCountOp(ex, entry) {
  const n = entry.sets.length;
  return n > 0 && n !== ex.sets ? { t: 'updEx', id: ex.id, patch: { sets: n } } : null;
}

function setInfo(ex, entry, i) {
  const last = lastSets(ex.id, entryTr(entry));
  const s = entry.sets[i];
  let ph = s.g ?? last[i] ?? null;
  if (!ph) {
    const py = pyrOf(ex, entry);
    if (py && i > 0) { // Pyramide: eine Stufe weiter als der Satz davor
      const p = setInfo(ex, entry, i - 1);
      ph = { weight: p.weight != null ? Math.max(0, p.weight + py.w) : null, reps: clampReps(ex, p.reps + py.r) };
    } else ph = [...last].reverse().find(Boolean) ?? null;
  }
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
// Werte eines Dropsatzes: Gewicht eingetragen, sonst vom letzten Mal, sonst 20 % leichter als davor;
// Wiederholungen eingetragen, sonst wie der Satz darüber
function dropInfo(ex, entry, i, k) {
  const d = entry.sets[i].drops[k];
  const prev = k ? dropInfo(ex, entry, i, k - 1) : setInfo(ex, entry, i);
  const ph = d.g ?? lastSets(ex.id, entryTr(entry))[i]?.drops?.[k]
    ?? (prev.weight != null ? { weight: dropWeight(prev.weight), reps: prev.reps } : null);
  const wTyped = parseNum(d.w);
  return { ph, weight: wTyped ?? ph?.weight ?? null, reps: d.r ?? prev.reps, ghostW: wTyped == null, ghostR: d.r == null };
}
// Schwerstes Gewicht der geänderten Sätze dieser Eingabe
function bestSetWeight(ex, entry) {
  let best = null;
  entry.sets.forEach((_, i) => { const inf = setInfo(ex, entry, i); if (inf.changed && inf.weight != null && (best == null || inf.weight > best)) best = inf.weight; });
  return best;
}
// Max für „% vom Max“: eingetragen bzw. bisheriges – oder ein schwererer Satz von heute
function maxUsed(ex, entry) {
  const base = parseNum(entry.max) ?? lastMax(ex.id);
  const best = bestSetWeight(ex, entry);
  return best != null && (base == null || best > base) ? best : base;
}
function maxNote(ex, entry) {
  const base = parseNum(entry.max) ?? lastMax(ex.id);
  const best = bestSetWeight(ex, entry);
  return best != null && (base == null || best > base) ? `Neues Max durch Satz: ${fmtNum(best)} kg (wird beim Speichern übernommen)` : '';
}
// Max-Feld und alle „% vom Max“ nach einer Eingabe aktualisieren
function refreshMaxUI() {
  if (!cur) return;
  for (const c of curItems()) {
    if (c.ex.type !== 'weight') continue;
    c.entry.sets.forEach((_, i) => { const p = $(`${setSel(c, i)} [data-pct]`); if (p) p.textContent = pctText(c.ex, c.entry, setInfo(c.ex, c.entry, i).weight); });
  }
  if (!cur.ex || cur.ex.type !== 'weight') return;
  const mx = maxUsed(cur.ex, cur.entry);
  const inp = $('input[data-bind=max]'); if (inp) inp.placeholder = mx != null ? fmtNum(mx) : '–';
  const note = $('#maxnote'); if (note) note.textContent = maxNote(cur.ex, cur.entry);
}
function pctText(ex, entry, weight) {
  const m = maxUsed(ex, entry);
  return (weight != null && m > 0) ? `${Math.round(weight / m * 100)} % vom Max` : '– % vom Max';
}
function entryRows(ex, entry, date, time, tr = '') {
  const rows = [], errors = [];
  entry.sets.forEach((s, i) => {
    const inf = setInfo(ex, entry, i);
    if (!inf.changed) return;
    if (ex.type === 'weight' && inf.weight == null) { errors.push(`${ex.name}: Satz ${i + 1} hat kein Gewicht`); return; }
    rows.push({ date, time, set: i + 1, weight: ex.type === 'weight' ? inf.weight : null, reps: inf.reps, tr });
    (s.drops || []).forEach((_, k) => {
      const di = dropInfo(ex, entry, i, k);
      if (di.weight == null) { errors.push(`${ex.name}: Satz ${i + 1}, Drop ${k + 1} hat kein Gewicht`); return; }
      rows.push({ date, time, set: i + 1, drop: k + 1, weight: di.weight, reps: di.reps, tr });
    });
  });
  let newMax = null;
  if (ex.type === 'weight') {
    const typed = parseNum(entry.max);
    const main = rows.filter(r => !r.drop); // Dropsätze zählen nicht fürs Max
    const best = main.length ? Math.max(...main.map(r => r.weight ?? 0)) : null;
    const base = typed ?? lastMax(ex.id);
    if (best != null && (base == null || best > base)) newMax = best;          // Satz schwerer als Max: Max anheben
    const m = newMax ?? typed;
    if (m != null) rows.unshift({ date, time, set: 'Max', weight: m, reps: null, tr });
  }
  return { rows, errors, newMax };
}
const entryChanged = (ex, entry) => { if (!entry) return false; const r = entryRows(ex, entry, '', ''); return r.rows.length + r.errors.length > 0; };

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
  const { parts: p, q } = route();
  afterRender = [];
  let html;
  if (p[0] === 'tr' && p[2] === 'ex') html = viewExercise(p[3], p[1]);
  else if (p[0] === 'tr' && p[2] === 'g') html = viewGroup(p[1], p[3]);
  else if (p[0] === 'tr' && p[1]) html = viewTraining(p[1]);
  else if (p[0] === 'ex' && p[1] === 'new') html = viewExerciseEdit(null, q);
  else if (p[0] === 'ex' && p[2] === 'edit') html = viewExerciseEdit(p[1], q);
  else if (p[0] === 'ex' && p[1]) html = viewExercise(p[1], null);
  else if (p[0] === 'fb' && p[1] === 'new') html = viewFeedbackEdit(null);
  else if (p[0] === 'fb' && p[1]) html = viewFeedbackEdit(p[1]);
  else if (p[0] === 'fb') html = viewFeedbackList();
  else html = viewHome();
  if (p[0] !== 'fb' || !p[1]) fbForm = null;
  if (!/^(tr|ex)$/.test(p[0]) || !/edit|new/.test(p.join('/'))) {
    // neue Übung nicht gespeichert: deren Fotos/Videos wieder verwerfen
    if (form && form.kind === 'ex' && !form.id && form.newId && !exById(form.newId)) discardGallery(form.newId);
    form = null;
  }
  openSwipe = null; sw = null;
  if (ui.grpPick && ui.grpPick.key !== location.hash) ui.grpPick = null;
  app.innerHTML = html + (ui.picker ? viewPicker() : '') + (ui.grpPick ? viewGroupPick() : '') + (ui.exportPrompt ? viewExportPrompt() : '');
  loadPhotos(app);
  afterRender.forEach(fn => fn());
}

// rename = „tr:<id>“ bzw. „ex:<id>“: Doppeltipp auf den Namen benennt um (generelle Regel für Namen)
function header(title, { back, right = '', fb = true, rename = '' } = {}) {
  const h1 = rename && ui.rename === rename
    ? `<input class="rename-in" data-rename-in="${rename}" value="${esc(title)}" enterkeyhint="done" aria-label="Neuer Name">`
    : `<h1 ${rename ? `data-rename="${rename}" title="Doppeltippen zum Umbenennen"` : ''}>${esc(title)}</h1>`;
  if (rename && ui.rename === rename) afterRender.push(() => { const i = $('.rename-in'); if (i) { i.focus(); i.select(); } });
  return `<header class="top">
    ${back ? `<a class="icon-btn" href="${back}" aria-label="Zurück">‹</a>` : ''}
    ${h1}${right}
    <span class="hbtns">${fb ? '<button class="hbtn fb-btn" data-act="openFb" title="Feedback" aria-label="Feedback geben">💬</button>' : ''}${saveBadge()}</span>
  </header>`;
}
const thumb = ex => `<span class="thumb" ${ex.photo ? `data-photo="${esc(ex.photo)}"` : ''}><span>${esc((ex.name[0] || '?').toUpperCase())}</span></span>`;
const exRow = (ex, href, right = '') =>
  `<a class="row" href="${href}">${thumb(ex)}<span class="row-name">${esc(ex.name)}${ex.type === 'bw' ? '<small class="tag">Körpergewicht</small>' : ''}</span>${right}<span class="chev">›</span></a>`;
// Element mit „nach links wischen → Löschen“ (handle = nur aus diesem Bereich wischbar)
const swipeWrap = (inner, kind, attrs = '', handle = '', label = 'Löschen') =>
  `<div class="swipe" data-kind="${kind}" ${attrs}${handle ? ` data-handle="${handle}"` : ''}><button class="swipe-del" data-act="swipeDel" tabindex="-1">${label}</button>${inner}</div>`;
const notFound = () => `${header('Nicht gefunden', { back: '#/' })}<main><p class="empty">Dieser Eintrag existiert nicht mehr.</p></main>`;

// ---------- Nach dem Training: in OneDrive speichern?
function viewExportPrompt() {
  return `<div class="backdrop" data-act="closeExport"></div>
  <div class="sheet" role="dialog" aria-label="In OneDrive speichern">
    <div class="sheet-head"><h3>In OneDrive speichern?</h3><button class="icon-btn" data-act="closeExport" aria-label="Schließen">✕</button></div>
    <p class="muted">Im nächsten Fenster <b>„In Dateien sichern“</b> wählen, dann <b>OneDrive → Fitness</b> und die vorhandene Datei <b>ersetzen</b>.</p>
    <button class="btn primary" data-act="export">In OneDrive speichern</button>
    <button class="btn" data-act="closeExport">Später</button>
  </div>`;
}

// ---------- Startseite
function homeExList() {
  const q = ui.homeSearch.trim().toLowerCase();
  const list = sortByName(state.model.exercises).filter(e => e.name.toLowerCase().includes(q));
  if (!list.length) return `<p class="empty">${state.model.exercises.length ? 'Keine Übung gefunden.' : 'Noch keine Übungen.'}</p>`;
  return list.map(ex => swipeWrap(exRow(ex, `#/ex/${ex.id}`), 'ex', `data-id="${ex.id}"`)).join('');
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
        return swipeWrap(`<a class="card" href="#/tr/${t.id}"><span class="card-title">${esc(t.name)}</span><span class="muted">${n} ${n === 1 ? 'Übung' : 'Übungen'}</span></a>`, 'tr', `data-id="${t.id}"`);
      }).join('') || '<p class="empty">Noch keine Trainings.</p>'}
      <button class="btn add" data-act="newTr">+ Training hinzufügen</button>
    </section>
    <section>
      <h2>Übungen</h2>
      <input class="search" type="search" placeholder="Übung suchen…" data-bind="homeSearch" value="${esc(ui.homeSearch)}">
      <div id="exlist">${homeExList()}</div>
      <a class="btn add" href="#/ex/new">+ Übung hinzufügen</a>
    </section>
    <section>
      <h2>Daten</h2>
      <div class="card-flat data-box">
        <p class="muted">${lastExportText()}${localStorage.getItem(LS.dirty) ? '<br><b class="warn">Es gibt ungesicherte Änderungen.</b>' : ''}</p>
        <button class="btn primary" data-act="export">In OneDrive speichern (Excel)</button>
        <label class="btn">Aus OneDrive laden<input type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" data-bind="importFile" hidden></label>
      </div>
    </section>
  </main>`;
}

// ---------- Training
function sessionExIds(t, d) {
  const ids = [...t.exercises];
  const running = d && d.trainingId === t.id;
  if (running) d.added.forEach(x => { if (!ids.includes(x)) ids.push(x); });
  const list = ids.filter(id => exById(id) && !(running && (d.removed || []).includes(id)));
  // im laufenden Training gilt die dort sortierte Reihenfolge (inkl. neu hinzugefügter Übungen)
  if (!running || !d.order) return list;
  const pos = id => { const k = d.order.indexOf(id); return k < 0 ? 1e9 : k; };
  return list.map((id, i) => ({ id, i })).sort((a, b) => pos(a.id) - pos(b.id) || a.i - b.i).map(x => x.id);
}
// Neue Reihenfolge nach dem Umsortieren speichern
function saveOrder(trId, ids) {
  const t = trById(trId);
  if (!t) return;
  // Supersatz-Einträge („g:<id>“) in ihre Übungen auflösen
  if (ids.some(x => x.startsWith('g:'))) {
    const sess = sessionExIds(t, draft());
    ids = ids.flatMap(x => { const g = x.startsWith('g:') && (t.groups || []).find(gr => `g:${gr.id}` === x); return g ? sess.filter(id => g.ex.includes(id)) : [x]; });
  }
  const perm = ids.filter(x => t.exercises.includes(x));
  t.exercises = [...perm, ...t.exercises.filter(x => !perm.includes(x))];
  saveTrainings();
  const d = draft();
  if (d && d.trainingId === trId) { d.order = ids; saveDraft(d); }
}
function viewTraining(id) {
  const t = trById(id);
  if (!t) return notFound();
  const d = draft();
  const running = d && d.trainingId === id;
  const other = d && !running ? trById(d.trainingId) : null;
  const ids = sessionExIds(t, d);
  const isDone = exId => running && entryChanged(exById(exId), d.ex[exId]);
  let pos = 0; // Anzahl Übungen vor dem jeweiligen Block (für „+ Übung hier einfügen“)
  const rows = trBlocks(t, ids).map((b, bi) => {
    const ins = bi > 0 ? insBtn('insEx', pos, '+ Übung hier einfügen') : '';
    pos += b.ids.length;
    const right = exId => (running && !t.exercises.includes(exId) ? '<small class="tag">neu</small>' : '') + (t.pyr?.[exId] ? '<small class="tag">Pyramide</small>' : '')
      + (isDone(exId) ? '<span class="check" title="bearbeitet">✓</span>' : '');
    if (b.group) { // Supersatz: normale Zeilen in einem leicht farbigen Kasten, Antippen öffnet die Rundenansicht
      const g = b.group;
      return ins + swipeWrap(`<div class="grp-box">${b.ids.map(x => exRow(exById(x), `#/tr/${id}/g/${g.id}`, right(x))).join('')}</div>`, 'grp', `data-id="g:${g.id}"`, '', 'Trennen');
    }
    const exId = b.ids[0];
    return ins + swipeWrap(exRow(exById(exId), `#/tr/${id}/ex/${exId}`, right(exId)), 'trex', `data-id="${exId}"`, '', 'Entfernen');
  }).join('') || '<p class="empty">Diesem Training sind noch keine Übungen zugeordnet.</p>';
  const free = ids.filter(x => !groupOf(t, x, ids)).length;
  const listBtns = `<div class="set-btns">
      <button class="btn" data-act="openGroup" ${free > 1 ? '' : 'disabled'}>Supersatz bilden</button>
      <button class="btn add" data-act="openPicker" data-pos="${ids.length}">+ Übung hinzufügen</button>
    </div>`;
  let actions;
  if (running) {
    actions = `<button class="btn primary" data-act="finish">Training beenden</button>
      <button class="btn danger-outline" data-act="abort">Abbrechen ohne Speichern</button>`;
  } else if (other) {
    actions = `<p class="hint">Es läuft bereits das Training „${esc(other.name)}“. <a href="#/tr/${other.id}">Dorthin wechseln</a></p>`;
  } else {
    actions = `<button class="btn primary" data-act="start">Training starten</button>`;
  }
  // Beschreibung: kleiner Stift rechts klappt ein Textfeld auf, so hoch wie der Text
  const desc = ui.descEdit === id
    ? `<div class="desc-box"><textarea class="desc-edit" data-bind="desc" rows="1" maxlength="400" placeholder="z. B. Fokus Oberkörper, 90 s Pause">${esc(t.desc || '')}</textarea>
        <button class="btn small" data-act="descDone">Fertig</button></div>`
    : `<div class="tr-desc-row">${t.desc ? `<p class="tr-desc">${esc(t.desc)}</p>` : '<p class="tr-desc muted">Beschreibung hinzufügen</p>'}
        <button class="icon-btn small edit" data-act="descEdit" aria-label="Beschreibung bearbeiten" title="Beschreibung bearbeiten">✎</button></div>`;
  if (ui.descEdit === id) afterRender.push(() => { const ta = $('.desc-edit'); if (ta) { autoGrow(ta); ta.focus(); ta.setSelectionRange(ta.value.length, ta.value.length); } });
  return `${header(t.name, { back: '#/', rename: `tr:${id}` })}
  <main>
    ${desc}
    ${running ? `<p class="pill">Training läuft seit ${d.startTime}</p>` : ''}
    <div class="list" data-sortable="${id}">${rows}</div>
    ${ids.length > 1 ? '<p class="hint sort-hint">Lange drücken und ziehen, um die Reihenfolge zu ändern. Nach links wischen entfernt eine Übung.</p>' : ''}
    ${listBtns}
    <div class="actions">${actions}</div>
  </main>`;
}
const autoGrow = ta => { ta.style.height = 'auto'; ta.style.height = `${ta.scrollHeight + 2}px`; };
// Supersatz einer Übung (nur wenn mindestens 2 seiner Übungen in dieser Einheit vorkommen)
function groupOf(t, exId, ids) {
  const g = (t.groups || []).find(gr => gr.ex.includes(exId));
  return g && ids.filter(x => g.ex.includes(x)).length > 1 ? g : null;
}
// Liste in Blöcke teilen: einzelne Übungen und Supersätze (an der Stelle ihrer ersten Übung)
function trBlocks(t, ids) {
  const out = [], seen = new Set();
  for (const x of ids) {
    const g = groupOf(t, x, ids);
    if (!g) { out.push({ ids: [x] }); continue; }
    if (seen.has(g.id)) continue;
    seen.add(g.id);
    out.push({ group: g, ids: ids.filter(y => g.ex.includes(y)) });
  }
  return out;
}
// „Supersatz bilden“ (Trainingsseite): Auswahl aus den Übungen ohne Gruppe
function viewGroupPick() {
  const t = trById(ui.grpPick.trId); if (!t) return '';
  const ids = sessionExIds(t, draft());
  const list = ids.filter(x => !groupOf(t, x, ids));
  return `<div class="backdrop" data-act="closeGroup"></div>
  <div class="sheet" role="dialog" aria-label="Supersatz bilden">
    <div class="sheet-head"><h3>Supersatz bilden</h3><button class="icon-btn" data-act="closeGroup" aria-label="Schließen">✕</button></div>
    <p class="muted sheet-note">Übungen auswählen, die du ohne Pause im Wechsel machst. Pro Runde machst du von jeder einen Satz.</p>
    <div class="sheet-list">${list.map(x => { const ex = exById(x); return `<label class="row check-row">${thumb(ex)}<span class="row-name">${esc(ex.name)}</span>
      <input type="checkbox" data-bind="grpSel" value="${x}" ${ui.grpPick.sel.includes(x) ? 'checked' : ''}></label>`; }).join('')}</div>
    <button class="btn primary" data-act="makeGroup">Verbinden</button>
  </div>`;
}
// ---------- Supersatz: alle Übungen der Gruppe nach Runden
function viewGroup(trId, gid) {
  const t = trById(trId);
  const g = t?.groups?.find(x => x.id === gid);
  if (!g) return notFound();
  const d = draft();
  const running = d && d.trainingId === trId;
  const ids = sessionExIds(t, d).filter(x => g.ex.includes(x));
  if (!ids.length) return notFound();
  const items = {};
  for (const x of ids) {
    const ex = exById(x);
    let entry;
    if (running) { if (!d.ex[x]) d.ex[x] = newEntry(ex, trId); entry = d.ex[x]; if (!entry.trId) entry.trId = trId; }
    else entry = newEntry(ex, trId);
    items[x] = { ex, entry };
  }
  if (running) saveDraft(d);
  cur = { mode: running ? 'training' : 'view', trId, items, order: ids };
  const editable = running;
  return `${header('Supersatz', { back: `#/tr/${trId}` })}
  <main class="exercise ${editable ? 'editing' : 'viewing'}">
    <p class="grp-names">${ids.map(x => esc(exById(x).name)).join(' <span class="muted">+</span> ')}</p>
    ${running ? '<p class="pill">Training läuft · Werte werden beim Beenden gespeichert</p>' : ''}
    <div id="rounds" ${editable ? 'data-setsort="rounds"' : ''}>${roundsHTML()}</div>
    ${editable ? '<p class="hint sort-hint">„Runde …“ lange drücken und ziehen, um eine Runde zu verschieben.</p>' : ''}
    ${editable ? `<div class="set-btns">
      <button class="btn" data-act="delRound" ${curItems().some(c => c.entry.sets.length > 1) ? '' : 'disabled'}>− Runde entfernen</button>
      <button class="btn add" data-act="addRound">+ Runde hinzufügen</button>
    </div>` : ''}
    <div class="actions">
      ${running ? '' : '<p class="hint">Starte das Training, um Werte einzutragen.</p>'}
      <a class="btn ${running ? 'primary' : ''}" href="#/tr/${trId}">Zurück zum Training</a>
    </div>
  </main>`;
}

// Übungen, die noch nicht in der Einheit sind (Auswahl für „+ Übung hinzufügen / hier einfügen“)
function pickCandidates() {
  const t = trById(ui.picker.trId), d = draft();
  const inSession = new Set(sessionExIds(t, d));
  const q = ui.pickSearch.trim().toLowerCase();
  return sortByName(state.model.exercises).filter(e => !inSession.has(e.id) && e.name.toLowerCase().includes(q));
}
function viewPicker() {
  const t = trById(ui.picker.trId);
  if (!t) return '';
  const running = draft()?.trainingId === t.id;
  const newHref = running ? '#/ex/new?session=1' : `#/ex/new?tr=${t.id}&back=${encodeURIComponent(`#/tr/${t.id}`)}`;
  return `<div class="backdrop" data-act="closePicker"></div>
  <div class="sheet" role="dialog" aria-label="Übung hinzufügen">
    <div class="sheet-head"><h3>Übung hinzufügen</h3><button class="icon-btn" data-act="closePicker" aria-label="Schließen">✕</button></div>
    <input class="search" type="search" placeholder="Übung suchen…" data-bind="pickSearch" value="${esc(ui.pickSearch)}">
    <div id="picklist" class="sheet-list">${pickList(pickCandidates())}</div>
    <a class="btn add" href="${newHref}" data-act="closePickerNav">+ Neue Übung erstellen</a>
  </div>`;
}
const pickList = list => list.map(ex => `<button class="row" data-act="pick" data-id="${ex.id}">${thumb(ex)}<span class="row-name">${esc(ex.name)}</span><span class="chev">+</span></button>`).join('')
  || '<p class="empty">Keine weiteren Übungen.</p>';

// ---------- Übung bearbeiten / neu
function viewExerciseEdit(id, q) {
  const ex = id ? exById(id) : null;
  if (id && !ex) return notFound();
  if (!form || form.key !== location.hash) {
    const trPre = q.get('tr');
    form = {
      key: location.hash, kind: 'ex', id, name: ex?.name || '', type: ex?.type || 'weight',
      rmin: ex?.rmin ?? 0, rmax: ex?.rmax ?? 20, photo: ex?.photo || '', newId: id ? null : uid(),
      trainings: ex ? state.trainings.filter(t => t.exercises.includes(id)).map(t => t.id) : (trPre ? [trPre] : []),
      session: q.has('session'), back: q.get('back') || '',
    };
  }
  const f = form;
  const back = f.back || (f.session ? `#/tr/${draft()?.trainingId}` : id ? `#/ex/${id}` : '#/');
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
    <div class="field"><span>Übungsbild</span>
      <div class="photo-lg ${f.photo ? '' : 'empty'}" ${f.photo ? `data-photo="${esc(f.photo)}" data-act="openTitle" data-ex="${id || f.newId}"` : ''}>${f.photo ? '' : 'Kein Übungsbild – unten Fotos hinzufügen'}</div>
    </div>
    ${galSection(id || f.newId)}
    <div class="field"><span>Bereich Wiederholungen („von“ = Vorschlag, solange es keine Werte vom letzten Mal gibt)</span>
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
// Seite mit mehreren Übungen (Supersatz) oder einer: cur.items = { exId: { ex, entry } }, sonst cur.ex/cur.entry
const curItems = () => cur?.items ? Object.values(cur.items) : cur ? [cur] : [];
const cx = el => { const c = el.closest('[data-ex]'); return (c && cur.items?.[c.dataset.ex]) || cur; };
const setSel = (c, i) => `.set[data-ex="${c.ex.id}"][data-i="${i}"]`;
function dropRow(ex, entry, i, k, editable) {
  const d = entry.sets[i].drops[k], di = dropInfo(ex, entry, i, k);
  // Drops werden immer mit ihrem Satz gespeichert, deshalb sind die Vorschläge dunkel (= übernommen)
  return `<div class="drop-row" data-k="${k}">
    <span class="drop-lbl">↳ Drop ${k + 1}</span>
    <input class="confirmed dw" inputmode="decimal" autocomplete="off" data-bind="dw" data-i="${i}" data-k="${k}" value="${esc(d.w ?? '')}"
      placeholder="${di.ph?.weight != null ? fmtNum(di.ph.weight) : ''}" aria-label="Gewicht Drop ${k + 1} in kg" ${editable ? '' : 'disabled'}>
    <input class="confirmed dr" inputmode="numeric" autocomplete="off" data-bind="dr" data-i="${i}" data-k="${k}" value="${esc(d.r ?? '')}"
      placeholder="${di.reps}" aria-label="Wiederholungen Drop ${k + 1}" ${editable ? '' : 'disabled'}>
    ${editable ? `<button class="step sm" data-act="dropRep" data-d="-1" data-i="${i}" data-k="${k}" aria-label="weniger">−</button>
    <button class="step sm" data-act="dropRep" data-d="1" data-i="${i}" data-k="${k}" aria-label="mehr">+</button>
    <button class="icon-btn small" data-act="delDrop" data-i="${i}" data-k="${k}" aria-label="Drop entfernen">✕</button>` : ''}
  </div>`;
}
function setCard(ex, entry, i, editable) {
  const s = entry.sets[i];
  const inf = setInfo(ex, entry, i);
  const drops = s.drops || [];
  const card = `<div class="set" data-ex="${ex.id}" data-i="${i}">
    <div class="set-head"><strong>Satz ${i + 1}</strong>
      ${editable && inf.ph ? `<button class="chip ${s.ok ? 'on' : ''}" data-act="same" data-i="${i}">${s.ok ? '✓ ' : ''}wie letztes Mal</button>` : ''}
      ${editable && ex.type === 'weight' ? `<button class="chip" data-act="addDrop" data-i="${i}">+ Drop</button>` : ''}
    </div>
    ${ex.type === 'weight' ? `<div class="weight-row">
      <label class="field inline"><span>Gewicht (kg)</span>
        <input inputmode="decimal" autocomplete="off" class="${s.ok ? 'confirmed' : ''}" data-bind="w" data-i="${i}" value="${esc(s.w ?? '')}"
          placeholder="${inf.ph?.weight != null ? fmtNum(inf.ph.weight) : ''}" ${editable ? '' : 'disabled'}></label>
      <span class="pct" data-pct="${i}">${pctText(ex, entry, inf.weight)}</span>
    </div>` : ''}
    <div class="weight-row reps-in">
      <label class="field inline"><span>Wiederholungen</span>
        <input inputmode="numeric" autocomplete="off" class="${s.ok ? 'confirmed' : ''}" data-bind="r" data-i="${i}" value="${esc(s.r ?? '')}"
          placeholder="${inf.reps}" ${editable ? '' : 'disabled'}></label>
      ${editable ? `<span class="rep-btns"><button class="step" data-act="rep" data-d="-1" data-i="${i}" aria-label="weniger">−</button>
      <button class="step" data-act="rep" data-d="1" data-i="${i}" aria-label="mehr">+</button></span>` : ''}
    </div>
    ${drops.length ? `<div class="drops">${drops.map((_, k) => dropRow(ex, entry, i, k, editable)).join('')}</div>` : ''}
  </div>`;
  // Löschen per Wischen über die Kopfzeile (der Regler darunter wird selbst seitlich gezogen)
  return editable ? swipeWrap(card, 'set',`data-i="${i}" data-ex="${ex.id}"`, '.set-head') : card;
}
// schmaler Knopf zwischen zwei Sätzen/Runden
const insBtn = (act, pos, label) => `<button class="ins" data-act="${act}" data-pos="${pos}">${label}</button>`;
const setsHTML = () => {
  const ed = cur.mode !== 'view';
  return cur.entry.sets.map((_, i) => (ed && i > 0 ? insBtn('insSet', i, '+ Satz hier einfügen') : '') + setCard(cur.ex, cur.entry, i, ed)).join('')
    || '<p class="empty">Keine Sätze.</p>';
};
// Supersatz: Sätze nach Runden (Runde 1 = Satz 1 jeder Übung, …)
function roundsHTML() {
  const its = cur.order.map(id => cur.items[id]);
  const n = Math.max(0, ...its.map(c => c.entry.sets.length));
  const ed = cur.mode !== 'view';
  let h = '';
  for (let r = 0; r < n; r++) {
    if (ed && r > 0) h += insBtn('insRound', r, '+ Runde hier einfügen');
    h += `<section class="round" data-i="${r}"><h3>Runde ${r + 1}</h3>
      ${its.filter(c => r < c.entry.sets.length).map(c => `<a class="round-ex" href="#/tr/${cur.trId}/ex/${c.ex.id}">${esc(c.ex.name)} <span class="chev">›</span></a>
        ${setCard(c.ex, c.entry, r, cur.mode !== 'view')}`).join('')}
    </section>`;
  }
  return h || '<p class="empty">Keine Sätze.</p>';
}

function viewExercise(exId, trId) {
  const ex = exById(exId);
  if (!ex) return notFound();
  const d = draft();
  let mode = 'view', entry;
  if (trId && d && d.trainingId === trId) {
    mode = 'training';
    if (!d.ex[exId]) { d.ex[exId] = newEntry(ex, trId); saveDraft(d); }
    entry = d.ex[exId];
    if (!entry.trId) entry.trId = trId;
  } else if (!trId && single && single.exId === exId) {
    mode = 'single'; entry = single.entry;
  } else {
    entry = newEntry(ex, trId);
  }
  cur = { ex, entry, mode, trId };
  const editable = mode !== 'view';
  const back = trId ? `#/tr/${trId}` : '#/';
  const editHref = `#/ex/${exId}/edit?back=${encodeURIComponent(location.hash)}`;
  const mx = maxUsed(ex, entry);
  // Diagramm-Filter: aus einem Training geöffnet = dieses Training, sonst „Alle“
  if (ui.chartKey !== location.hash) { ui.chartKey = location.hash; ui.chartTr = trId ? (trById(trId)?.name ?? '') : ''; }
  const trNames = [...new Set([...(trId && trById(trId) ? [trById(trId).name] : []), ...exTrainings(exId)])];
  const chartNames = ex.type === 'weight' ? ['Gewichtsverlauf', 'Gesamtgewicht'] : ['Max. Wiederholungen', 'Summe Wiederholungen'];
  afterRender.push(drawCharts);
  // Aus einem Training heraus gibt es kein „Bearbeiten“: alles Nötige lässt sich direkt hier anpassen
  return `${header(ex.name, { back, rename: `ex:${exId}`, right: trId ? '' : `<a class="icon-btn edit" href="${editHref}" aria-label="Bearbeiten" title="Bearbeiten">✎</a>` })}
  <main class="exercise ${editable ? 'editing' : 'viewing'}">
    ${ex.photo ? `<div class="photo-lg tappable" data-photo="${esc(ex.photo)}" data-act="openTitle" data-ex="${exId}" aria-label="Galerie öffnen"></div>` : ''}
    ${mode === 'training' ? `<p class="pill">Training läuft · Werte werden beim Beenden gespeichert</p>` : ''}
    ${mode === 'single' ? `<p class="pill">Einzelne Übung erfassen</p>` : ''}
    ${editable ? entryHTML(ex, entry, trId, mx) : highlightsHTML(ex, trId)}
    <div class="actions">
      ${mode === 'view' && !trId ? '<button class="btn primary" data-act="startSingle">Einzelne Übung erfassen</button>' : ''}
      ${mode === 'view' && trId ? '<p class="hint">Starte das Training, um Werte einzutragen.</p>' : ''}
      ${mode === 'single' ? '<button class="btn primary" data-act="saveSingle">Speichern</button><button class="btn" data-act="cancelSingle">Abbrechen</button>' : ''}
      ${mode === 'training' ? `<a class="btn primary" href="${back}">Zurück zum Training</a>` : ''}
    </div>
    <section class="charts">
      <div class="ranges time" role="group" aria-label="Zeitraum">
        ${[['3m', '3 Monate'], ['6m', '6 Monate'], ['1y', '1 Jahr'], ['2y', '2 Jahre'], ['all', 'Gesamt']]
          .map(([k, l]) => `<button class="chip ${ui.range === k ? 'on' : ''}" data-act="range" data-r="${k}">${l}</button>`).join('')}
      </div>
      <div class="seg-switch" role="group" aria-label="Diagramm">
        ${['a', 'b'].map((k, i) => `<button class="${ui.chart === k ? 'on' : ''}" data-act="chartSwitch" data-c="${k}">${chartNames[i]}</button>`).join('')}
      </div>
      ${trNames.length ? `<div class="ranges tr-filter" role="group" aria-label="Training">
        ${['', ...trNames].map(n => `<button class="chip ${ui.chartTr === n ? 'on' : ''}" data-act="chartTr" data-n="${esc(n)}">${n ? esc(n) : 'Alle Trainings'}</button>`).join('')}
      </div>` : ''}
      <div class="chart" id="chart1"></div>
    </section>
    ${galSection(exId)}
  </main>`;
}

// Eingabe (Training oder „Einzelne Übung erfassen“): Max, Satzschema, Sätze
function entryHTML(ex, entry, trId, mx) {
  return `${ex.type === 'weight' ? `<div class="max-row card-flat">
      <label class="field inline"><span>Max-Gewicht (kg)</span>
        <input inputmode="decimal" autocomplete="off" data-bind="max" value="${esc(entry.max ?? '')}" placeholder="${mx != null ? fmtNum(mx) : '–'}"></label>
      <small class="muted max-note" id="maxnote">${maxNote(ex, entry)}</small>
    </div>` : ''}
    ${trId && trById(trId) ? schemeBox(ex, trById(trId)) : ''}
    <div id="sets" data-setsort="sets">${setsHTML()}</div>
    ${entry.sets.length > 1 ? '<p class="hint sort-hint">Satz an der Kopfzeile lange drücken und ziehen, um ihn zu verschieben.</p>' : ''}
    <div class="set-btns">
      <button class="btn" data-act="delLastSet" ${entry.sets.length > 1 ? '' : 'disabled'}>− Satz entfernen</button>
      <button class="btn add" data-act="addSet">+ Satz hinzufügen</button>
    </div>`;
}
// Übersicht (nicht in der Eingabe): nur die Highlights aus den Daten
function highlightsHTML(ex, trId) {
  const ss = sessions(ex.id).filter(s => s.sets.length);
  const fmtD = s => fmtDate(s.t);
  const tile = (label, val, sub = '') => `<div class="hl"><span class="hl-label">${label}</span><b class="hl-val">${val}</b>${sub ? `<small class="muted">${sub}</small>` : ''}</div>`;
  const tiles = [];
  if (ex.type === 'weight') {
    const mxs = sessions(ex.id).filter(s => s.max != null), m = mxs[mxs.length - 1];
    tiles.push(tile('Max-Gewicht', m ? `${fmtNum(m.max)} kg` : '–', m ? fmtD(m) : ''));
    // schwerster Satz: höchstes Gewicht, bei Gleichstand mehr Wiederholungen (nur Hauptsätze)
    let best = null;
    for (const s of ss) for (const r of s.sets) if (r.weight != null && (!best || r.weight > best.r.weight || (r.weight === best.r.weight && (r.reps ?? 0) > (best.r.reps ?? 0)))) best = { r, s };
    tiles.push(tile('Schwerster Satz', best ? `${fmtNum(best.r.weight)} kg × ${best.r.reps ?? '–'}` : '–', best ? fmtD(best.s) : ''));
  } else {
    let best = null;
    for (const s of ss) for (const r of s.sets) if (r.reps != null && (!best || r.reps > best.r.reps)) best = { r, s };
    tiles.push(tile('Meiste Wiederholungen', best ? `${best.r.reps}` : '–', best ? `in einem Satz · ${fmtD(best.s)}` : ''));
  }
  const tr = trId && trById(trId)?.name;
  const nTr = tr ? ss.filter(s => s.sets.some(r => (r.tr || '') === tr)).length : 0;
  tiles.push(tile('Trainings', `${ss.length}`, tr ? `davon ${nTr} in „${esc(tr)}“` : ss.length ? `zuletzt ${fmtD(ss[ss.length - 1])}` : ''));
  return `<div class="highlights">${tiles.join('')}</div>`;
}
// Satzschema dieser Übung im Training: normal oder Pyramide (mit Stufe je Satz)
function schemeBox(ex, t) {
  const py = t.pyr?.[ex.id];
  const stepper = (k, v, unit) => `<div class="pyr-step"><span class="muted">${k === 'w' ? 'Gewicht' : 'Wdh.'} je Satz</span>
    <button class="step sm" data-act="pyrStep" data-k="${k}" data-d="-1" aria-label="weniger">−</button>
    <b>${signed(v).replace('.', ',')} ${unit}</b>
    <button class="step sm" data-act="pyrStep" data-k="${k}" data-d="1" aria-label="mehr">+</button></div>`;
  return `<div class="card-flat scheme">
    <div class="scheme-head"><span class="muted">Satzschema in „${esc(t.name)}“</span></div>
    <div class="seg-switch">
      <button class="${py ? '' : 'on'}" data-act="scheme" data-v="n">Normal</button>
      <button class="${py ? 'on' : ''}" data-act="scheme" data-v="p">Pyramide</button>
    </div>
    ${py ? `${ex.type === 'weight' ? stepper('w', py.w, 'kg') : ''}${stepper('r', py.r, '')}
      <small class="muted">Neue Sätze gehen automatisch eine Stufe weiter. Werte vom letzten Mal haben Vorrang.</small>` : ''}
  </div>`;
}
// Teil-Updates innerhalb einer Satzkarte (Fokus bleibt erhalten)
function updateSetUI(c, i) {
  const card = $(setSel(c, i));
  if (!card) return;
  const s = c.entry.sets[i], inf = setInfo(c.ex, c.entry, i);
  const pct = $('[data-pct]', card); if (pct) pct.textContent = pctText(c.ex, c.entry, inf.weight);
  const ri = $('input[data-bind=r]', card);
  if (ri) { ri.placeholder = inf.reps; ri.classList.toggle('confirmed', s.ok); if (document.activeElement !== ri) ri.value = s.r ?? ''; }
  const w = $('input[data-bind=w]', card);
  if (w) { w.classList.toggle('confirmed', s.ok); w.placeholder = inf.ph?.weight != null ? fmtNum(inf.ph.weight) : ''; }
  const chip = $('[data-act=same]', card); if (chip) { chip.classList.toggle('on', s.ok); chip.textContent = (s.ok ? '✓ ' : '') + 'wie letztes Mal'; }
  (s.drops || []).forEach((_, k) => {
    const row = $(`.drop-row[data-k="${k}"]`, card); if (!row) return;
    const di = dropInfo(c.ex, c.entry, i, k);
    $('input.dw', row).placeholder = di.ph?.weight != null ? fmtNum(di.ph.weight) : '';
    const dr = $('input.dr', row); dr.placeholder = di.reps;
    if (document.activeElement !== dr) dr.value = c.entry.sets[i].drops[k].r ?? '';
  });
}
// ab Satz i alles aktualisieren (Pyramiden- und Drop-Vorschläge hängen vom Satz davor ab)
const updateSetsFrom = (c, i) => { for (let j = i; j < c.entry.sets.length; j++) updateSetUI(c, j); };
function persistEntry() {
  if (cur?.mode !== 'training') return;
  const d = draft(); if (!d) return;
  for (const c of curItems()) d.ex[c.ex.id] = c.entry;
  saveDraft(d);
}
function rerenderSets() {
  if (cur.items) { $('#rounds').innerHTML = roundsHTML(); const b = $('[data-act=delRound]'); if (b) b.disabled = !curItems().some(c => c.entry.sets.length > 1); return; }
  $('#sets').innerHTML = setsHTML();
  const b = $('[data-act=delLastSet]'); if (b) b.disabled = cur.entry.sets.length <= 1;
}

// =====================================================================
// Diagramme
// =====================================================================
function rangeFrom(ex, allPts) {
  const now = Date.now();
  const months = { '3m': 3, '6m': 6, '1y': 12, '2y': 24 }[ui.range];
  if (months) { const d = new Date(); d.setMonth(d.getMonth() - months); return d.getTime(); }
  return Math.min(toTs(ex.created), ...allPts.map(p => p.t), now - 864e5);
}
// tr = nur Sätze aus diesem Training (das Max-Gewicht gilt immer über alle Trainings)
function chartData(ex, tr = '') {
  const ss = sessions(ex.id), withSets = sessions(ex.id, tr || null).filter(s => s.sets.length);
  if (ex.type === 'weight') {
    return [
      { title: 'Gewichtsverlauf', unit: 'kg', series: [
        { name: 'Maximalgewicht', cls: 's1', step: true, points: ss.filter(s => s.max != null).map(s => ({ t: s.t, v: s.max })) },
        { name: 'Schwerstes Satzgewicht', cls: 's2', points: withSets.map(s => ({ t: s.t, v: Math.max(...s.sets.map(r => r.weight ?? 0)) })) },
      ] },
      { title: 'Insgesamt bewegtes Gewicht pro Training', unit: 'kg', series: [
        { name: 'Bewegtes Gewicht', cls: 's1', points: withSets.map(s => ({ t: s.t, v: [...s.sets, ...s.drops].reduce((a, r) => a + (r.weight ?? 0) * (r.reps ?? 0), 0) })) },
      ] },
    ];
  }
  return [
    { title: 'Maximale Wiederholungen in einem Satz', unit: 'Wdh.', series: [
      { name: 'Max. Wiederholungen', cls: 's1', points: withSets.map(s => ({ t: s.t, v: Math.max(...s.sets.map(r => r.reps ?? 0)) })) },
    ] },
    { title: 'Wiederholungen gesamt pro Training', unit: 'Wdh.', series: [
      { name: 'Wiederholungen gesamt', cls: 's1', points: withSets.map(s => ({ t: s.t, v: [...s.sets, ...s.drops].reduce((a, r) => a + (r.reps ?? 0), 0) })) },
    ] },
  ];
}
function drawCharts() {
  if (!cur?.ex) return;
  const charts = chartData(cur.ex, ui.chartTr);
  const all = charts.flatMap(c => c.series.flatMap(s => s.points));
  const from = rangeFrom(cur.ex, all), to = Date.now();
  const el = $('#chart1');
  if (el) drawChart(el, charts[ui.chart === 'b' ? 1 : 0], from, to);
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
  // Antippen zeigt den Wert; er bleibt stehen, bis man woanders auf den Bildschirm tippt
  hit.addEventListener('pointerdown', show);
  hit.addEventListener('pointermove', ev => { if (ev.pointerType === 'mouse' || ev.buttons) show(ev); });
}
document.addEventListener('pointerdown', e => {
  if (e.target.closest?.('.plot .hit')) return;
  $$('.plot .tip').forEach(t => { t.hidden = true; });
  $$('.plot .cross').forEach(c => c.setAttribute('visibility', 'hidden'));
});

// =====================================================================
// Aktionen
// =====================================================================
const ACTIONS = {
  export: () => exportExcel(),
  closeExport() { ui.exportPrompt = false; render(); },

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
    const ops = [], errs = [], maxes = [];
    const trName = t?.name || 'Training';
    let rowOps = 0, setsChanged = false;
    for (const [exId, entry] of Object.entries(d.ex)) {
      const ex = exById(exId); if (!ex) continue;
      if ((d.removed || []).includes(exId)) continue;
      const { rows, errors, newMax } = entryRows(ex, entry, date, time, trName);
      errs.push(...errors);
      if (rows.length) { ops.push({ t: 'rows', id: exId, rows }); rowOps++; }
      if (newMax != null) maxes.push(`${ex.name} ${fmtNum(newMax)} kg`);
      // Satzanzahl für dieses Training merken
      if (t && entry.sets.length > 0 && t.sets[exId] !== entry.sets.length) { t.sets[exId] = entry.sets.length; setsChanged = true; }
    }
    if (errs.length) { alert('Bitte prüfen:\n\n' + errs.join('\n')); return; }
    if (!rowOps && !confirm('Es wurden keine Werte geändert. Training trotzdem beenden?')) return;
    if (setsChanged) saveTrainings();
    const added = d.added.filter(x => t && !t.exercises.includes(x) && exById(x));
    if (added.length && confirm(`Neu hinzugefügte Übungen dauerhaft ins Training „${t.name}“ übernehmen?\n\n${added.map(x => '• ' + exById(x).name).join('\n')}`)) {
      t.exercises.push(...added);
      // an der Stelle einsortieren, an die sie im Training geschoben wurden
      if (d.order) { const pos = id => { const k = d.order.indexOf(id); return k < 0 ? 1e9 : k; }; t.exercises.sort((a, b) => pos(a) - pos(b)); }
      saveTrainings();
    }
    localStorage.removeItem(LS.draft);
    if (ops.length) commitOps(ops);
    toast(maxes.length ? `Neues Max: ${maxes.join(', ')}` : rowOps ? 'Training gespeichert' : 'Training beendet');
    ui.exportPrompt = !!localStorage.getItem(LS.dirty);
    go('#/');
  },
  // Übung hinzufügen (unten) bzw. an einer Stelle einfügen – mit und ohne laufendes Training
  openPicker(el) { ui.picker = { trId: route().parts[1], pos: +el.dataset.pos }; ui.pickSearch = ''; render(); },
  insEx(el) { ACTIONS.openPicker(el); },
  closePicker() { ui.picker = false; render(); },
  closePickerNav(el) { ui.picker = false; go(el.getAttribute('href').slice(1)); },
  pick(el) {
    const p = ui.picker; const t = p && trById(p.trId); if (!t) return;
    const id = el.dataset.id, d = draft(), running = d && d.trainingId === t.id;
    const ids = sessionExIds(t, d);
    if (running) {
      if ((d.removed || []).includes(id)) d.removed = d.removed.filter(x => x !== id);
      else if (!d.added.includes(id)) d.added.push(id);
      saveDraft(d);
    } else if (!t.exercises.includes(id)) t.exercises.push(id);
    ids.splice(Math.min(p.pos, ids.length), 0, id);
    saveOrder(t.id, ids);
    ui.picker = false; render();
  },
  // Training anlegen: sofort mit Platzhalternamen, der Name ist gleich zum Umbenennen offen
  newTr() {
    let name = 'Neues Training', n = 2;
    while (state.trainings.some(t => t.name.toLowerCase() === name.toLowerCase())) name = `Neues Training ${n++}`;
    const id = uid();
    state.trainings.push({ id, name, desc: '', exercises: [], sets: {}, pyr: {}, groups: [] });
    saveTrainings();
    ui.rename = `tr:${id}`;
    go(`#/tr/${id}`);
  },
  descEdit() { ui.descEdit = route().parts[1]; render(); },
  descDone() { const ta = $('.desc-edit'); if (ta) saveDesc(ta); ui.descEdit = null; render(); },

  // Sätze: ein neuer Satz übernimmt die Werte des Satzes darüber (fest bleibt fest, grau bleibt grau)
  addSet() { addSetTo(cur); persistEntry(); rerenderSets(); refreshMaxUI(); },
  insSet(el) { insertSetAt(cur, +el.dataset.pos); persistEntry(); rerenderSets(); refreshMaxUI(); },
  insRound(el) { const pos = +el.dataset.pos; curItems().forEach(c => insertSetAt(c, Math.min(pos, c.entry.sets.length))); persistEntry(); rerenderSets(); refreshMaxUI(); },
  delLastSet() { if (cur.entry.sets.length > 1) { cur.entry.sets.pop(); persistEntry(); rerenderSets(); refreshMaxUI(); } },
  // Supersatz: Runde = je Übung ein Satz
  addRound() { curItems().forEach(addSetTo); persistEntry(); rerenderSets(); refreshMaxUI(); },
  delRound() { curItems().forEach(c => { if (c.entry.sets.length > 1) c.entry.sets.pop(); }); persistEntry(); rerenderSets(); refreshMaxUI(); },
  // Dropsätze
  addDrop(el) {
    const c = cx(el), s = c.entry.sets[+el.dataset.i];
    (s.drops ||= []).push(newDrop()); persistEntry(); rerenderSets();
  },
  delDrop(el) {
    const c = cx(el), s = c.entry.sets[+el.dataset.i];
    s.drops.splice(+el.dataset.k, 1); if (!s.drops.length) delete s.drops;
    persistEntry(); rerenderSets();
  },
  dropRep(el) {
    const c = cx(el), i = +el.dataset.i, k = +el.dataset.k;
    const d = c.entry.sets[i].drops[k];
    d.r = Math.max(0, dropInfo(c.ex, c.entry, i, k).reps + +el.dataset.d);
    const dr = $(`${setSel(c, i)} .drop-row[data-k="${k}"] input.dr`); if (dr) dr.value = d.r;
    persistEntry(); updateSetUI(c, i);
  },
  // Satzschema der Übung im Training: normal oder Pyramide
  scheme(el) {
    const t = trById(cur.trId); if (!t) return;
    t.pyr ||= {};
    if (el.dataset.v === 'p') t.pyr[cur.ex.id] ||= { w: cur.ex.type === 'weight' ? 5 : 0, r: -2 };
    else delete t.pyr[cur.ex.id];
    saveTrainings(); render();
  },
  pyrStep(el) {
    const p = trById(cur.trId)?.pyr?.[cur.ex.id]; if (!p) return;
    const k = el.dataset.k;
    p[k] = Math.round((p[k] + +el.dataset.d * (k === 'w' ? 2.5 : 1)) * 100) / 100;
    saveTrainings(); render();
  },
  // Supersatz-Gruppen
  openGroup() { ui.grpPick = { key: location.hash, trId: route().parts[1], sel: [] }; render(); },
  closeGroup() { ui.grpPick = null; render(); },
  makeGroup() {
    const g = ui.grpPick; const t = g && trById(g.trId); if (!t) return;
    const ids = sessionExIds(t, draft());
    const sel = ids.filter(id => g.sel.includes(id));
    if (sel.length < 2) return alert('Bitte mindestens zwei Übungen auswählen.');
    (t.groups ||= []).push({ id: uid(), ex: sel });
    // Übungen der Gruppe direkt hintereinander einsortieren (an der Stelle der ersten)
    const rest = ids.filter(id => !sel.includes(id));
    rest.splice(ids.slice(0, ids.indexOf(sel[0])).filter(id => !sel.includes(id)).length, 0, ...sel);
    saveOrder(t.id, rest); // speichert auch die Trainings
    ui.grpPick = null;
    toast('Supersatz gebildet');
    render();
  },
  chartSwitch(el) {
    ui.chart = el.dataset.c; localStorage.setItem(LS.chart, ui.chart);
    $$('.seg-switch button').forEach(b => b.classList.toggle('on', b === el)); drawCharts();
  },
  chartTr(el) { ui.chartTr = el.dataset.n; $$('.tr-filter .chip').forEach(c => c.classList.toggle('on', c === el)); drawCharts(); },
  same(el) {
    const s = cx(el).entry.sets[+el.dataset.i];
    s.ok = !s.ok; if (s.ok) { s.w = null; s.r = null; }
    persistEntry(); rerenderSets(); refreshMaxUI();
  },
  rep(el) {
    const c = cx(el), i = +el.dataset.i, s = c.entry.sets[i], inf = setInfo(c.ex, c.entry, i);
    s.r = clampReps(c.ex, inf.reps + +el.dataset.d);
    const ri = $(`${setSel(c, i)} input[data-bind=r]`); if (ri) ri.value = s.r;
    s.ok = false; persistEntry(); updateSetsFrom(c, i); refreshMaxUI();
  },
  range(el) { ui.range = el.dataset.r; $$('.ranges.time .chip').forEach(c => c.classList.toggle('on', c === el)); drawCharts(); },

  // Einzelne Übung
  startSingle() { single = { exId: cur.ex.id, entry: newEntry(cur.ex) }; render(); },
  cancelSingle() { single = null; render(); },
  saveSingle() {
    const now = new Date();
    const { rows, errors, newMax } = entryRows(cur.ex, single.entry, iso(now), hhmm(now), SINGLE);
    if (errors.length) { alert('Bitte prüfen:\n\n' + errors.join('\n')); return; }
    const so = setCountOp(cur.ex, single.entry);
    single = null;
    const ops = [...(rows.length ? [{ t: 'rows', id: cur.ex.id, rows }] : []), ...(so ? [so] : [])];
    if (ops.length) commitOps(ops);
    toast(newMax != null ? `Gespeichert · Neues Max: ${fmtNum(newMax)} kg` : rows.length ? 'Gespeichert' : 'Keine Werte geändert – nichts eingetragen');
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
    const id = f.id || f.newId;
    const photo = f.photo || '';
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
    form = null;
    toast('Übung gespeichert');
    if (location.hash === target) render(); else go(target);
  },
  delEx() {
    if (!deleteExercise(exById(form.id))) return;
    form = null;
    go('#/');
  },

  // Löschen per Wischen
  swipeDel(el) {
    const w = el.closest('.swipe'); if (!w) return;
    const { kind, id } = w.dataset;
    closeSwipe();
    if (kind === 'fb') { saveFeedback(feedbackList().filter(f => f.id !== id)); toast('Feedback gelöscht'); render(); }
    else if (kind === 'tr') { if (deleteTraining(trById(id))) render(); }
    else if (kind === 'ex') { if (deleteExercise(exById(id))) render(); }
    else if (kind === 'trex') removeFromTraining(w.closest('[data-sortable]').dataset.sortable, id);
    else if (kind === 'grp') {
      const t = trById(w.closest('[data-sortable]').dataset.sortable);
      t.groups = (t.groups || []).filter(g => `g:${g.id}` !== id);
      saveTrainings(); toast('Supersatz getrennt'); render();
    }
    else if (kind === 'set') {
      const c = cx(w);
      if (c.entry.sets.length <= 1) { toast('Mindestens ein Satz bleibt'); return; }
      c.entry.sets.splice(+w.dataset.i, 1); persistEntry(); rerenderSets(); refreshMaxUI();
    }
  },

  // Feedback
  openFb() {
    if (route().parts[0] !== 'fb') ui.fbFrom = { hash: location.hash || '#/', page: pageLabel() };
    go('#/fb');
  },
  saveFb() {
    const title = (fbForm.title || '').trim();
    if (!title) return alert('Bitte eine Überschrift eingeben.');
    const list = feedbackList();
    const f = fbForm.id && list.find(x => x.id === fbForm.id);
    if (f) { f.title = title; f.text = (fbForm.text || '').trim(); }
    else { const now = new Date(); list.push({ id: uid(), date: iso(now), time: hhmm(now), page: fbForm.page, title, text: (fbForm.text || '').trim() }); }
    saveFeedback(list);
    fbForm = null;
    toast('Feedback gespeichert');
    go('#/fb');
  },
  delFb() {
    if (!confirm('Dieses Feedback löschen?')) return;
    saveFeedback(feedbackList().filter(f => f.id !== fbForm.id));
    fbForm = null; toast('Feedback gelöscht'); go('#/fb');
  },

  // Galerie
  openMedia(el) { viewer = { exId: el.dataset.ex, i: +el.dataset.i }; renderViewer(); },
  async openTitle(el) {
    const exId = el.dataset.ex;
    const list = await galList(exId);
    viewer = { exId, i: Math.max(0, list.findIndex(m => m.n === curTitle(exId))) };
    renderViewer();
  },
  closeMedia() { viewer = null; renderViewer(); },
  navMedia(el) { viewer.i += +el.dataset.d; renderViewer(); },
  async titleMedia() {
    const list = await galList(viewer.exId);
    setTitle(viewer.exId, list[viewer.i].n);
    toast('Als Übungsbild gesetzt');
    render(); renderViewer();
  },
  async delMedia() {
    const { exId } = viewer;
    const list = await galList(exId);
    const m = list[viewer.i];
    if (!confirm(`${m.kind === 'video' ? 'Dieses Video' : 'Dieses Foto'} löschen?`)) return;
    const rest = list.filter(x => x !== m);
    await galSave(exId, rest);
    forgetMedia(m.n);
    if (m.n === curTitle(exId)) setTitle(exId, rest.find(x => x.kind === 'image')?.n || '');
    if (!rest.length) viewer = null;
    render(); renderViewer();
  },

};

function deleteExercise(ex) {
  if (!ex) return false;
  if (!confirm(`„${ex.name}“ wirklich löschen?\n\nDas Excel-Blatt mit allen Einträgen sowie alle Fotos und Videos werden ebenfalls gelöscht. Das kann nicht rückgängig gemacht werden (nur über den OneDrive-Versionsverlauf).`)) return false;
  discardGallery(ex.id);
  if (ex.photo) forgetMedia(ex.photo);
  pushOp({ t: 'delEx', id: ex.id });
  let changed = false;
  for (const t of state.trainings) {
    if (t.exercises.includes(ex.id)) { t.exercises = t.exercises.filter(x => x !== ex.id); changed = true; }
    if (t.sets?.[ex.id]) { delete t.sets[ex.id]; changed = true; }
    if (t.pyr?.[ex.id]) { delete t.pyr[ex.id]; changed = true; }
    if (dropFromGroups(t, ex.id)) changed = true;
  }
  if (changed) saveTrainings();
  const d = draft();
  if (d) { d.added = d.added.filter(x => x !== ex.id); delete d.ex[ex.id]; saveDraft(d); }
  toast('Übung gelöscht');
  return true;
}
function deleteTraining(t) {
  if (!t) return false;
  if (draft()?.trainingId === t.id) { alert('Dieses Training läuft gerade. Bitte erst beenden oder abbrechen.'); return false; }
  if (!confirm(`Training „${t.name}“ löschen?\n\nDie Übungen und ihre Daten bleiben erhalten.`)) return false;
  state.trainings = state.trainings.filter(x => x !== t);
  saveTrainings();
  toast('Training gelöscht');
  return true;
}
// Übung aus den Supersätzen eines Trainings nehmen (Gruppen mit weniger als 2 Übungen lösen sich auf)
function dropFromGroups(t, exId) {
  const before = JSON.stringify(t.groups || []);
  t.groups = (t.groups || []).map(g => ({ ...g, ex: g.ex.filter(x => x !== exId) })).filter(g => g.ex.length > 1);
  return JSON.stringify(t.groups) !== before;
}
// Übung aus einem Training nehmen (die Übung selbst bleibt). Im laufenden Training nur für diese Einheit.
function removeFromTraining(trId, exId) {
  const t = trById(trId), d = draft(), ex = exById(exId);
  if (!t || !ex) return;
  if (d && d.trainingId === trId) {
    if (entryChanged(ex, d.ex[exId]) && !confirm(`„${ex.name}“ aus diesem Training nehmen? Die eingetragenen Werte werden verworfen.`)) return;
    delete d.ex[exId];
    if (d.added.includes(exId)) d.added = d.added.filter(x => x !== exId);
    else d.removed = [...new Set([...(d.removed || []), exId])];
    saveDraft(d);
    toast(`„${ex.name}“ für dieses Training entfernt`);
  } else {
    t.exercises = t.exercises.filter(x => x !== exId);
    dropFromGroups(t, exId);
    saveTrainings();
    toast(`„${ex.name}“ aus „${t.name}“ entfernt`);
  }
  render();
}

const BIND = {
  homeSearch(el) { ui.homeSearch = el.value; $('#exlist').innerHTML = homeExList(); loadPhotos($('#exlist')); },
  pickSearch(el) { ui.pickSearch = el.value; $('#picklist').innerHTML = pickList(pickCandidates()); loadPhotos($('#picklist')); },
  desc(el) { autoGrow(el); },
  f(el) { form[el.dataset.k] = el.value; },
  ftr(el) { form.trainings = el.checked ? [...new Set([...form.trainings, el.value])] : form.trainings.filter(x => x !== el.value); },
  importFile(el) { const f = el.files && el.files[0]; el.value = ''; if (f) importExcel(f); },
  async media(el) {
    const files = [...(el.files || [])];
    el.value = '';
    if (!files.length) return;
    toast(files.length > 1 ? `${files.length} Dateien werden gespeichert …` : 'Wird gespeichert …');
    await addMedia(el.dataset.ex, files);
    toast(files.length > 1 ? `${files.length} Dateien hinzugefügt` : 'Hinzugefügt');
    render();
  },
  w(el) { const c = cx(el), i = +el.dataset.i, s = c.entry.sets[i]; s.w = el.value; s.ok = false; persistEntry(); updateSetsFrom(c, i); refreshMaxUI(); },
  r(el) { const c = cx(el), i = +el.dataset.i, s = c.entry.sets[i]; s.r = toReps(el.value); s.ok = false; persistEntry(); updateSetsFrom(c, i); refreshMaxUI(); },
  dr(el) { const c = cx(el), i = +el.dataset.i; c.entry.sets[i].drops[+el.dataset.k].r = toReps(el.value); persistEntry(); updateSetUI(c, i); },
  dw(el) { const c = cx(el), i = +el.dataset.i; c.entry.sets[i].drops[+el.dataset.k].w = el.value; persistEntry(); updateSetUI(c, i); },
  max(el) { cur.entry.max = el.value; persistEntry(); updateSetsFrom(cur, 0); refreshMaxUI(); },
  grpSel(el) { const g = ui.grpPick; g.sel = el.checked ? [...new Set([...g.sel, el.value])] : g.sel.filter(x => x !== el.value); },
  fb(el) { fbForm[el.dataset.k] = el.value; },
};

document.addEventListener('click', e => {
  const el = e.target.closest('[data-act]');
  if (!el) return;
  const fn = ACTIONS[el.dataset.act];
  if (!fn) return;
  e.preventDefault();
  fn(el, e);
});
// ---------- Beschreibung eines Trainings direkt auf der Trainingsseite
function saveDesc(ta) {
  const t = trById(route().parts[1]); if (!t) return;
  const v = ta.value.trim();
  if ((t.desc || '') !== v) { t.desc = v; saveTrainings(); }
}
// ---------- Umbenennen per Doppeltipp auf den Namen (Training, Übung)
let lastTap = { key: '', t: 0 };
document.addEventListener('click', e => {
  const h = e.target.closest('[data-rename]'); if (!h) return;
  const now = Date.now(), key = h.dataset.rename;
  if (lastTap.key === key && now - lastTap.t < 450) { lastTap = { key: '', t: 0 }; ui.rename = key; render(); }
  else lastTap = { key, t: now };
});
function renameItem(key, name) {
  const [kind, id] = key.split(':');
  if (kind === 'tr') {
    const t = trById(id); if (!t || t.name === name) return;
    if (name.toLowerCase() === SINGLE.toLowerCase()) return alert(`„${SINGLE}“ ist für einzeln erfasste Übungen reserviert. Bitte einen anderen Namen wählen.`);
    if (state.trainings.some(x => x.id !== id && x.name.trim().toLowerCase() === name.toLowerCase())) return alert('Es gibt bereits ein Training mit diesem Namen.');
    // Namen in den bisherigen Einträgen (Spalte „Training“) mitändern
    if ((state.model.exercises || []).some(e => (state.model.entries[e.id] || []).some(r => r.tr === t.name))) commitOps([{ t: 'renTr', from: t.name, to: name }]);
    t.name = name; saveTrainings(); toast('Umbenannt');
  } else if (kind === 'ex') {
    const ex = exById(id); if (!ex || ex.name === name) return;
    if (state.model.exercises.some(e => e.id !== id && e.name.trim().toLowerCase() === name.toLowerCase())) return alert('Es gibt bereits eine Übung mit diesem Namen.');
    pushOp({ t: 'updEx', id, patch: { name } }); toast('Umbenannt');
  }
}
function finishRename(inp, save) {
  if (!ui.rename) return;
  const key = inp.dataset.renameIn, name = inp.value.trim();
  ui.rename = null;
  if (save && name) renameItem(key, name);
  render();
}
document.addEventListener('keydown', e => {
  const inp = e.target.closest?.('.rename-in'); if (!inp) return;
  if (e.key === 'Enter') { e.preventDefault(); finishRename(inp, true); }
  else if (e.key === 'Escape') finishRename(inp, false);
});
document.addEventListener('focusout', e => {
  if (e.target.classList?.contains('rename-in')) finishRename(e.target, true);
  else if (e.target.classList?.contains('desc-edit')) saveDesc(e.target);
});
const onBind = e => { const el = e.target; const b = el.dataset && el.dataset.bind; if (b && BIND[b]) BIND[b](el, e); };
document.addEventListener('input', e => { if (e.target.type !== 'file') onBind(e); });
document.addEventListener('change', e => {
  if (e.target.type === 'file' || e.target.type === 'checkbox' || e.target.type === 'radio') onBind(e);
  if (e.target.dataset.bind === 'f' && e.target.type === 'radio') render();
});

// =====================================================================
// Übungen im Training umsortieren: lange drücken, dann ziehen
// =====================================================================
const LONG_PRESS_MS = 350;
// Übungen im Training, Sätze einer Übung (über die Kopfzeile) und Runden eines Supersatzes (über „Runde …“)
const ITEM = '[data-sortable] > .swipe, [data-setsort] > .swipe, [data-setsort] > .round';
const ROWS = ':scope > .swipe, :scope > .round';
let drag = null;        // { row, list, rows, startX, startY, from, to, step, active, timer }
let blockClick = false; // Klick nach dem Ziehen/Wischen nicht als „Öffnen“ werten
function dragStart(target, x, y) {
  const row = target.closest(ITEM);
  if (!row || drag || target.closest('.swipe-del')) return;
  if (row.parentElement.dataset.setsort && (target.closest('button, input') || !target.closest(row.classList.contains('round') ? '.round > h3' : '.set-head'))) return;
  drag = { row, list: row.parentElement, startX: x, startY: y, active: false };
  drag.timer = setTimeout(() => {
    const d = drag; if (!d) return;
    closeSwipe();
    d.active = true;
    d.rows = [...d.list.querySelectorAll(ROWS)];
    d.from = d.to = d.rows.indexOf(row);
    const n = d.rows.length; // mittlerer Abstand (Sätze sind unterschiedlich hoch)
    d.step = n > 1 ? (d.rows[n - 1].getBoundingClientRect().top - d.rows[0].getBoundingClientRect().top) / (n - 1) : row.offsetHeight + 8;
    row.classList.add('dragging'); d.list.classList.add('sorting');
    try { if (navigator.vibrate && navigator.userActivation?.hasBeenActive) navigator.vibrate(15); } catch { /* egal */ }
  }, LONG_PRESS_MS);
}
function dragMove(e, x, y) {
  const d = drag; if (!d) return;
  if (!d.active) { if (Math.abs(y - d.startY) > 8 || Math.abs(x - d.startX) > 8) dragStop(); return; } // Scrollen/Wischen statt Ziehen
  e.preventDefault();
  const dy = y - d.startY;
  d.row.style.transform = `translateY(${dy}px)`;
  d.to = Math.max(0, Math.min(d.rows.length - 1, d.from + Math.round(dy / d.step)));
  d.rows.forEach((r, i) => {
    if (r === d.row) return;
    const s = d.from < d.to && i > d.from && i <= d.to ? -d.step : d.from > d.to && i < d.from && i >= d.to ? d.step : 0;
    r.style.transform = s ? `translateY(${s}px)` : '';
  });
}
function dragStop(e) {
  const d = drag; if (!d) return;
  clearTimeout(d.timer); drag = null;
  if (!d.active) return;
  if (e && e.cancelable) e.preventDefault();
  blockClick = true; setTimeout(() => { blockClick = false; }, 400);
  d.rows.forEach(r => { r.style.transform = ''; });
  d.row.classList.remove('dragging'); d.list.classList.remove('sorting');
  if (d.to === d.from) return;
  if (d.list.dataset.setsort) { // Satz bzw. Runde verschieben
    (d.list.dataset.setsort === 'sets' ? [cur] : curItems()).forEach(c => moveSet(c, d.from, d.to));
    persistEntry(); rerenderSets(); refreshMaxUI();
    return;
  }
  const ids = d.rows.map(r => r.dataset.id);
  ids.splice(d.to, 0, ids.splice(d.from, 1)[0]);
  saveOrder(d.list.dataset.sortable, ids);
  render();
}
// ---------- Nach links wischen → „Löschen“-Knopf
const SWIPE_W = 96;
let sw = null;          // laufende Wischgeste
let openSwipe = null;   // aktuell aufgeklapptes Element
const swipeContent = w => w.querySelector(':scope > :not(.swipe-del)');
function closeSwipe(except) {
  if (!openSwipe || openSwipe === except) return;
  const c = swipeContent(openSwipe); if (c) c.style.transform = '';
  openSwipe.classList.remove('open'); openSwipe = null;
}
function swipeStart(target, x, y) {
  sw = null;
  if (target.closest('.swipe-del')) return;
  const w = target.closest('.swipe');
  if (!w || (w.dataset.handle && !target.closest(w.dataset.handle))) return;
  sw = { w, c: swipeContent(w), startX: x, startY: y, base: w === openSwipe ? -SWIPE_W : 0, dx: 0, mode: null };
}
function swipeMove(e, x, y) {
  const s = sw; if (!s || drag?.active) return;
  const dx = x - s.startX, dy = y - s.startY;
  if (!s.mode) {
    if (Math.abs(dx) > 10 && Math.abs(dx) > Math.abs(dy) * 1.2) { s.mode = 'h'; closeSwipe(s.w); s.w.classList.add('swiping'); }
    else if (Math.abs(dy) > 10) { sw = null; return; }
    else return;
  }
  if (e.cancelable) e.preventDefault();
  s.dx = Math.min(0, Math.max(-SWIPE_W * 1.5, s.base + dx));
  s.c.style.transform = `translateX(${s.dx}px)`;
}
function swipeEnd(e) {
  const s = sw; sw = null;
  if (!s || s.mode !== 'h') return;
  if (e && e.cancelable) e.preventDefault();
  blockClick = true; setTimeout(() => { blockClick = false; }, 400);
  s.w.classList.remove('swiping');
  if (s.dx < -SWIPE_W / 2) { s.c.style.transform = `translateX(${-SWIPE_W}px)`; s.w.classList.add('open'); openSwipe = s.w; }
  else { s.c.style.transform = ''; s.w.classList.remove('open'); if (openSwipe === s.w) openSwipe = null; }
}

const pStart = (t, x, y) => { swipeStart(t, x, y); dragStart(t, x, y); };
const pMove = (e, x, y) => { dragMove(e, x, y); swipeMove(e, x, y); };
const pEnd = e => { swipeEnd(e); dragStop(e); };
document.addEventListener('touchstart', e => { if (e.touches.length === 1) pStart(e.target, e.touches[0].clientX, e.touches[0].clientY); else { dragStop(); sw = null; } }, { passive: true });
document.addEventListener('touchmove', e => pMove(e, e.touches[0].clientX, e.touches[0].clientY), { passive: false });
document.addEventListener('touchend', pEnd, { passive: false });
document.addEventListener('touchcancel', () => { dragStop(); sw = null; });
document.addEventListener('mousedown', e => { if (e.button === 0) pStart(e.target, e.clientX, e.clientY); });
document.addEventListener('mousemove', e => { if (e.buttons & 1) pMove(e, e.clientX, e.clientY); });
document.addEventListener('mouseup', pEnd);
document.addEventListener('click', e => {
  if (e.target.closest('.swipe-del')) return;                      // „Löschen“ antippen
  if (blockClick) { e.preventDefault(); e.stopPropagation(); blockClick = false; return; }
  if (openSwipe) { e.preventDefault(); e.stopPropagation(); closeSwipe(); } // Tippen woanders klappt nur zu
}, true);
document.addEventListener('contextmenu', e => { if (e.target.closest(ITEM)) e.preventDefault(); });
document.addEventListener('dragstart', e => { if (e.target.closest && e.target.closest('[data-sortable]')) e.preventDefault(); });

window.addEventListener('hashchange', () => {
  const { parts: p } = route();
  if (single && !(p[0] === 'ex' && p[1] === single.exId && !p[2])) single = null;
  ui.picker = false; ui.descEdit = null;
  if (ui.rename && !location.hash.includes(ui.rename.split(':')[1])) ui.rename = null;
  if (viewer) { viewer = null; renderViewer(); }
  window.scrollTo(0, 0);
  render();
});
let resizeT;
window.addEventListener('resize', () => { clearTimeout(resizeT); resizeT = setTimeout(() => { if ($('#chart1')) drawCharts(); }, 150); });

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
  // einmalig bzw. nach Änderungen: Max-Gewicht an schwerere Sätze angleichen
  const fixed = runMaxFix();
  render();
  if (fixed) toast(`Max-Gewicht bei ${fixed} Einträgen an schwerere Sätze angepasst`);
  // Daten dauerhaft behalten (iOS/Browser sollen den Speicher nicht automatisch leeren)
  if (navigator.storage?.persist) navigator.storage.persist().catch(() => {});
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => {});
}
init();
