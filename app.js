'use strict';
/* Hannes Pumper Notizbuch – Fitness-Tracker
   Daten liegen im App-Speicher des Handys (Excel-Arbeitsmappe als base64, Fotos in IndexedDB).
   „Sichern“ exportiert Fitness.xlsx über das Teilen-Menü, „Laden“ stellt sie wieder her. */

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
    case 'session': { // Einheit (Datum + Uhrzeit) nachträglich ersetzen bzw. löschen (rows leer, max null)
      if (!ex) break;
      const same = r => r.date === op.date && (r.time || '') === (op.time || '');
      m.entries[ex.id] = (m.entries[ex.id] || []).filter(r => !same(r));
      if (op.max != null) m.entries[ex.id].push({ date: op.date, time: op.time, set: 'Max', weight: op.max, reps: null, tr: op.tr || '' });
      m.entries[ex.id].push(...op.rows);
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
  chart: localStorage.getItem(LS.chart) === 'b' ? 'b' : 'a', chartTr: '', chartKey: null, fbFrom: null, grpPick: null, strava: '', hist: null };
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
// Laufende Einheit dieses Trainings (nur lesen, zwischengespeichert) oder null
function sessOf(t) {
  const raw = localStorage.getItem(LS.draft);
  if (raw !== sessOf.raw) { sessOf.raw = raw; try { sessOf.d = raw ? JSON.parse(raw) : null; } catch { sessOf.d = null; } }
  const d = sessOf.d;
  return d && t && d.trainingId === t.id ? d : null;
}
// Supersätze und Satzschema: im laufenden Training gilt die Kopie der Einheit (Änderungen nur für dieses Mal)
const trGroups = t => sessOf(t)?.groups || t?.groups || [];
const trPyr = t => sessOf(t)?.pyr || t?.pyr || {};
function editStruct(t, fn) {
  const d = draft();
  if (d && d.trainingId === t.id) {
    const s = { groups: structuredClone(d.groups || t.groups || []), pyr: structuredClone(d.pyr || t.pyr || {}) };
    fn(s); d.groups = s.groups; d.pyr = s.pyr; saveDraft(d);
  } else { t.groups ||= []; t.pyr ||= {}; fn(t); saveTrainings(); }
}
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
    pyr: t.pyr && typeof t.pyr === 'object' ? { ...t.pyr } : {},     // Pyramide je Übung: Schlüssel vorhanden = an
    drops: t.drops && typeof t.drops === 'object' ? { ...t.drops } : {}, // geplante Dropsätze je Übung: Anzahl je Satz
    groups: Array.isArray(t.groups) ? t.groups.filter(g => g && Array.isArray(g.ex) && g.ex.length > 1).map(g => ({ id: String(g.id || uid()), ex: g.ex.map(String) })) : [],
  }));
}
const signed = v => (v > 0 ? '+' : '') + String(v);
function trainingsSheet() {
  const nm = id => exById(id)?.name;
  const aoa = [['ID', 'Name', 'Übungs-IDs', 'Übungen', 'Beschreibung', 'Sätze', 'Pyramide', 'Supersätze', 'Drops'],
    ...state.trainings.map(t => [t.id, t.name, t.exercises.join(','), t.exercises.map(nm).filter(Boolean).join(', '), t.desc || '',
      Object.entries(t.sets || {}).filter(([id, n]) => exById(id) && n > 0).map(([id, n]) => `${nm(id)}=${n}`).join(', '),
      Object.keys(t.pyr || {}).filter(id => exById(id)).map(id => `${nm(id)}=ja`).join(', '),
      (t.groups || []).map(g => g.ex.map(nm).filter(Boolean)).filter(l => l.length > 1).map(l => l.join(' + ')).join('; '),
      Object.entries(t.drops || {}).filter(([id, a]) => exById(id) && Array.isArray(a) && a.length).map(([id, a]) => `${nm(id)}=${a.join('/')}`).join(', ')])];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [{ wch: 14 }, { wch: 22 }, { wch: 30 }, { wch: 50 }, { wch: 40 }, { wch: 50 }, { wch: 40 }, { wch: 50 }, { wch: 40 }];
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
// „Bankdrücken LH=0/0/1“ -> { exId: [0, 0, 1] } (geplante Dropsätze je Satz)
function parseDropList(s, exercises) {
  const out = {};
  for (const [id, v] of parseNameList(s, exercises)) {
    const a = v.split('/').map(x => Math.max(0, parseInt(x, 10) || 0));
    if (a.length) out[id] = a; // „0/0/0“ = bewusst keine Drops geplant
  }
  return out;
}
// „Klimmzüge=ja, Dips Brust=ja“ -> { exId: {} } (Pyramide an; ältere Werte wie „+5/-2/hz“ zählen ebenfalls als „an“)
function parsePyrList(s, exercises) {
  const out = {};
  for (const [id, v] of parseNameList(s, exercises)) if (!/^(nein|0|)$/i.test(v.trim())) out[id] = {};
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
    toast('Gesichert');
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
        desc: String(r[4] ?? ''), sets: parseSetList(r[5], m.exercises), pyr: parsePyrList(r[6], m.exercises), groups: parseGroupList(r[7], m.exercises), drops: parseDropList(r[8], m.exercises) }));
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
  if (!t) return 'Noch nie gesichert';
  const days = Math.floor((Date.now() - t) / 864e5);
  return `Gesichert: ${fmtDate(t)}, ${hhmm(new Date(t))} Uhr${days >= 1 ? ` (vor ${days} ${days === 1 ? 'Tag' : 'Tagen'})` : ''}`;
}
function saveBadge() {
  const dirty = !!localStorage.getItem(LS.dirty);
  return dirty
    ? '<button class="sync s-warn" data-act="openSync" title="Nicht gesichert" aria-label="Nicht gesichert, Daten öffnen">✕</button>'
    : '<button class="sync s-ok" data-act="openSync" title="Gesichert" aria-label="Gesichert, Daten öffnen">✓</button>';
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
    <a class="btn add" href="#/fb/new">+ Feedback</a>
    <div class="list fb-list" data-tl="date">
      ${list.map(f => swipeWrap(`<a class="row fb-row" href="#/fb/${f.id}"><span class="row-name fb-text"><b>${esc(f.title)}</b>
        <small class="muted">${fmtDate(toTs(f.date, f.time))}, ${esc(f.time)} · ${esc(f.page)}</small></span><span class="chev">›</span></a>`, 'fb', `data-id="${f.id}" data-tl-key="${esc(f.date || '')}" data-tl-title="${esc(f.title)}"`)).join('')
        || '<p class="empty">Noch kein Feedback.</p>'}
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
      ${id ? '<button class="btn danger-outline" data-act="delFb">Löschen</button>' : ''}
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
const curTitle = exId => exById(exId)?.photo || '';
function setTitle(exId, n) {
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
      <label class="btn">Aufnehmen<input type="file" accept="image/*,video/*" capture="environment" data-bind="media" data-ex="${exId}" hidden></label>
      <label class="btn">Hochladen<input type="file" accept="image/*,video/*" multiple data-bind="media" data-ex="${exId}" hidden></label>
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
// Drop-Vorschlag: halbiert das vorherige Gewicht (Satz bzw. Drop davor), auf 2,5 kg gerundet
const dropWeight = w => { const raw = w / 2, v = Math.round(raw / 2.5) * 2.5; return v > 0 ? v : Math.round(raw * 2) / 2; };
const clampReps = (ex, v) => Math.max(0, v);
// eingetippte Wiederholungen: leer/ungültig = kein Eintrag (grauer Vorschlag gilt)
const toReps = v => { const n = parseInt(String(v).trim(), 10); return n >= 0 ? n : null; };
// Pyramiden-Einstellung der Übung im Training dieser Eingabe (null = normal)
const pyrOf = (ex, entry) => (entry?.trId && trPyr(trById(entry.trId))[ex.id]) || null;
// Name des Trainings, zu dem eine Eingabe gehört (null = Einzelerfassung)
const entryTr = entry => entry?.trId ? (trById(entry.trId)?.name ?? null) : null;
// Satzanzahl: im Training die dort zuletzt verwendete, sonst die der Übung, sonst aus den Einträgen
function defaultSetCount(ex, trId) {
  const n = trId ? trById(trId)?.sets?.[ex.id] : 0;
  if (n > 0) return n;
  return ex.sets > 0 ? ex.sets : Math.max(1, lastSets(ex.id, trId ? trById(trId)?.name : null).length);
}
// Geplante Dropsätze je Satz in diesem Training (Anzahl je Satz, z. B. [0, 0, 1]); null = nichts geplant
const plannedDrops = (ex, trId) => (trId && trById(trId)?.drops?.[ex.id]) || null;
const dropCounts = entry => entry.sets.map(s => s.drops?.length || 0);
// Drop-Plan aus einer Eingabe ins Training übernehmen (beim Planen und beim Beenden); true = geändert
function rememberDrops(t, ex, entry) {
  if (!t || ex.type !== 'weight') return false;
  const cnt = dropCounts(entry), old = JSON.stringify(t.drops?.[ex.id] || null);
  t.drops ||= {};
  if (cnt.some(Boolean) || t.drops[ex.id]) t.drops[ex.id] = cnt; // einmal geplant: auch „keine Drops“ bleibt Plan
  return JSON.stringify(t.drops[ex.id] || null) !== old;
}
function newEntry(ex, trId = null) {
  const last = lastSets(ex.id, trId ? trById(trId)?.name : null), plan = plannedDrops(ex, trId);
  // Dropsätze: geplante Anzahl aus dem Training, sonst wie beim letzten Mal (Werte als graue Vorschläge)
  const sets = Array.from({ length: defaultSetCount(ex, trId) }, (_, i) => {
    const s = newSet();
    const k = ex.type !== 'weight' ? 0 : plan ? (plan[i] || 0) : (last[i]?.drops?.length || 0);
    if (k) s.drops = Array.from({ length: k }, newDrop);
    return s;
  });
  return { max: '', trId, sets };
}
// Neuer Satz übernimmt die Werte des Satzes darüber (fest bleibt fest, grau bleibt grau),
// Dropsätze werden mit übernommen
function addSetTo(c) {
  const { ex, entry } = c, sets = entry.sets, n = sets.length;
  const s = newSet();
  if (n) {
    if (pyrOf(ex, entry)) { sets.push(s); return; } // Pyramide: Werte rechnet setInfo aus Satz 1
    const inf = setInfo(ex, entry, n - 1);
    const vals = { weight: inf.weight, reps: inf.reps };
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

// Pyramide: immer hin und zurück mit einfacher Spitze – Satz k hat k Wdh. (1, 2 … Spitze … 2, 1),
// das Gewicht gilt einmalig für alle Sätze (aus Satz 1)
const pyrReps = (n, i) => Math.min(i, n - 1 - i) + 1;
function setInfo(ex, entry, i) {
  if (!pyrOf(ex, entry)) return setInfoBase(ex, entry, i);
  const p = setInfoBase(ex, entry, 0), reps = pyrReps(entry.sets.length, i);
  const changed = ex.type === 'weight' ? p.changed : true; // Körpergewicht: nichts einzutragen, alles steht fest
  return { ph: { weight: p.weight, reps }, changed, weight: p.weight, reps, ghostW: p.ghostW, ghostR: false };
}
function setInfoBase(ex, entry, i) {
  const last = lastSets(ex.id, entryTr(entry));
  const s = entry.sets[i];
  const ph = s.g ?? last[i] ?? [...last].reverse().find(Boolean) ?? null;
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
// Werte eines Dropsatzes: Gewicht eingestellt (−/+ oder eingetippt), sonst Satzgewicht / (Drop-Nr. + 1);
// Wiederholungen immer wie der Satz
function dropInfo(ex, entry, i, k) {
  const d = entry.sets[i].drops[k], set = setInfo(ex, entry, i);
  const prev = k ? dropInfo(ex, entry, i, k - 1).weight : set.weight; // Drop davor (eingetragen oder Vorschlag)
  const sug = prev != null ? dropWeight(prev) : null;
  const wTyped = parseNum(d.w);
  return { ph: sug != null ? { weight: sug, reps: set.reps } : null, weight: wTyped ?? sug, reps: set.reps, ghostW: wTyped == null, ghostR: false };
}
// Schwerstes Gewicht der geänderten Sätze dieser Eingabe
function bestSetWeight(ex, entry) {
  let best = null;
  if (cur?.mode === 'plan') return null; // Planung ohne laufendes Training speichert nichts
  entry.sets.forEach((_, i) => { const inf = setInfo(ex, entry, i); if ((inf.changed || inf.ph) && inf.weight != null && (best == null || inf.weight > best)) best = inf.weight; });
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
// all = auch nicht eingetragene Sätze mit grauem Wert speichern (geöffnete Übung im Training, Einzelerfassung)
function entryRows(ex, entry, date, time, tr = '', all = false) {
  const rows = [], errors = [];
  entry.sets.forEach((s, i) => {
    const inf = setInfo(ex, entry, i);
    if (!inf.changed && !(all && inf.ph)) return;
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
// wird beim Beenden etwas gespeichert (eingetragene oder graue Werte)?
const entrySaves = (ex, entry) => !!entry && entryRows(ex, entry, '', '', '', true).rows.some(r => r.set !== 'Max');

// =====================================================================
// Zeitleiste links an langen Listen (für Linkshänder, wie im Tourenbuch):
// Liste mit data-tl="date" (Zeilen mit data-tl-key = ISO-Datum) oder data-tl="alpha" (data-tl-key = Name)
// bekommt ab 8 Zeilen die Leiste. Griff ziehen springt durch die Liste, Monat/Datum bzw. Anfangsbuchstabe
// erscheint groß in der Bildschirmmitte. Antippen der Leiste springt direkt. Listen in einem Fenster
// (z. B. „+ Übung“) scrollen im Fenster, alle anderen mit der Seite.
// =====================================================================
const TL_MIN = 8;
let tlState = null, tlList = null;
const MONTHS = ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'];
const tlRows = list => list ? [...list.children].filter(x => x.dataset.tlKey !== undefined) : [];
const tlMark = (list, key) => list.dataset.tl === 'date' ? (key || '').slice(0, 4) : (key || '?').trim().charAt(0).toUpperCase();
const tlScroller = list => list.matches('.sheet-list') ? list : list.closest('.sheet-list');
// sichtbarer Bereich der Liste: im Fenster dessen Rand, sonst unter der Kopfzeile
function tlBounds(list) {
  const sc = tlScroller(list);
  if (sc) { const r = sc.getBoundingClientRect(); return { top: r.top + 4, bottom: r.bottom - 4 }; }
  return { top: ($('header.top')?.getBoundingClientRect().bottom || 60) + 8, bottom: innerHeight - 16 };
}
function ensureTimeline() {
  if (!$('#tl')) document.body.insertAdjacentHTML('beforeend', `<div class="tl" id="tl" aria-hidden="true">
    <div class="tl-track"></div><div class="tl-years"></div><div class="tl-thumb"></div>
  </div><div class="tl-bubble" id="tlBubble" hidden></div>`);
  return $('#tl');
}
// Welche lange Liste steht gerade am meisten im Bild? Ist ein Fenster offen, nur Listen darin
function activeTlList() {
  const inSheet = !!$('.sheet');
  let best = null, bestH = 140;
  for (const l of $$(inSheet ? '.sheet [data-tl]' : '[data-tl]')) {
    if (tlRows(l).length < TL_MIN) continue;
    const r = l.getBoundingClientRect(), b = tlBounds(l);
    const h = Math.min(b.bottom, r.bottom) - Math.max(b.top, r.top);
    if (h > bestH) { best = l; bestH = h; }
  }
  return best;
}
function updateTimeline() {
  const tl = ensureTimeline();
  $$('[data-tl]').forEach(l => l.classList.toggle('with-tl', tlRows(l).length >= TL_MIN));
  if (tlState?.active) return;
  const list = activeTlList();
  tl.classList.toggle('visible', !!list);
  if (!list) { tlList = null; return; }
  tl.classList.toggle('in-sheet', !!tlScroller(list));
  if (list !== tlList || list.dataset.tlSig !== String(tlRows(list).length)) {
    tlList = list;
    list.dataset.tlSig = String(tlRows(list).length);
    // Marken: Jahre bzw. Anfangsbuchstaben an der Stelle ihrer ersten Zeile
    const rows = tlRows(list), n = rows.length, seen = new Set(), marks = [];
    rows.forEach((row, i) => {
      const k = tlMark(list, row.dataset.tlKey);
      if (k && !seen.has(k)) { seen.add(k); marks.push({ k, f: n > 1 ? i / (n - 1) : 0 }); }
    });
    let last = -1;
    $('.tl-years', tl).innerHTML = marks.filter(m => { if (m.f - last < 0.06) return false; last = m.f; return true; })
      .map(m => `<span style="top:${(m.f * 100).toFixed(1)}%">${esc(m.k)}</span>`).join('');
    tl.classList.toggle('alpha', list.dataset.tl === 'alpha');
  }
  const r = list.getBoundingClientRect(), b = tlBounds(list);
  const top = Math.max(b.top, r.top), bottom = Math.min(b.bottom, r.bottom);
  tl.style.top = `${top}px`;
  tl.style.bottom = `${innerHeight - bottom}px`;
  // Griff an die Zeile in der Mitte des sichtbaren Bereichs
  const rows = tlRows(list), mid = (b.top + b.bottom) / 2;
  let i = rows.findIndex(row => row.getBoundingClientRect().bottom >= mid);
  if (i < 0) i = rows.length - 1;
  setThumb(rows.length > 1 ? i / (rows.length - 1) : 0);
}
function setThumb(f) { const th = $('#tl .tl-thumb'); if (th) th.style.top = `${(f * 100).toFixed(2)}%`; }
document.addEventListener('scroll', () => { if (!tlState?.active) updateTimeline(); }, { passive: true, capture: true });
window.addEventListener('resize', () => updateTimeline());

function timelinePick(y) {
  const tl = $('#tl'), list = tlList, rows = tlRows(list);
  if (!rows.length) return;
  const r = $('.tl-track', tl).getBoundingClientRect();
  if (!(r.height > 0)) return;
  const f = Math.min(1, Math.max(0, (y - r.top) / r.height));
  const i = Math.round(f * (rows.length - 1)), row = rows[i];
  if (!row) return;
  setThumb(rows.length > 1 ? i / (rows.length - 1) : 0);
  if (tlState && tlState.i !== i) {
    tlState.i = i;
    $$('.tl-hit').forEach(x => x.classList.remove('tl-hit'));
    row.classList.add('tl-hit');
    const rr = row.getBoundingClientRect(), b = tlBounds(list), sc = tlScroller(list);
    const dy = rr.top - (b.top + b.bottom) / 2 + rr.height / 2;
    if (sc) sc.scrollTop += dy; else window.scrollTo(0, window.scrollY + dy);
  }
  const key = row.dataset.tlKey, title = esc(row.dataset.tlTitle || '');
  const bb = $('#tlBubble');
  if (list.dataset.tl === 'date' && key) {
    const d = new Date(toTs(key));
    bb.innerHTML = `<b>${MONTHS[d.getMonth()]} ${d.getFullYear()}</b><span>${fmtDate(d.getTime())}${title ? ` · ${title}` : ''}</span>`;
  } else bb.innerHTML = `<b class="tl-letter">${esc(tlMark(list, key))}</b><span>${title}</span>`;
  bb.style.top = `${Math.min(innerHeight - 60, Math.max(90, y))}px`;
  bb.hidden = false;
}
const tlClear = ms => setTimeout(() => {
  if (tlState) return;
  const bb = $('#tlBubble'); if (bb) bb.hidden = true;
  $$('.tl-hit').forEach(x => x.classList.remove('tl-hit'));
}, ms);
// Griff anfassen: sofort aktiv
document.addEventListener('pointerdown', ev => {
  const th = ev.target.closest?.('#tl.visible .tl-thumb'); if (!th || !tlList) return;
  ev.preventDefault();
  tlState = { id: ev.pointerId, active: true, i: -1 };
  try { th.setPointerCapture(ev.pointerId); } catch {}
  $('#tl').classList.add('active');
  timelinePick(ev.clientY);
});
document.addEventListener('pointermove', ev => { if (tlState?.active && ev.pointerId === tlState.id) timelinePick(ev.clientY); });
const tlEnd = ev => {
  if (!tlState || ev.pointerId !== tlState.id) return;
  tlState = null;
  $('#tl')?.classList.remove('active');
  $('#tlBubble').hidden = true;
  tlClear(700);
  updateTimeline();
};
document.addEventListener('pointerup', tlEnd);
document.addEventListener('pointercancel', tlEnd);
// Antippen der Leiste: direkt an diese Stelle springen
document.addEventListener('click', ev => {
  if (!ev.target.closest?.('#tl.visible') || ev.target.closest('.tl-thumb') || !tlList) return;
  tlState = { id: -1, active: false, i: -1 };
  timelinePick(ev.clientY);
  tlState = null;
  tlClear(900);
});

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
  else if (p[0] === 'ex' && p[1]) html = viewExercise(p[1], null);
  else if (p[0] === 'fb' && p[1] === 'new') html = viewFeedbackEdit(null);
  else if (p[0] === 'fb' && p[1]) html = viewFeedbackEdit(p[1]);
  else if (p[0] === 'fb') html = viewFeedbackList();
  else html = viewHome();
  if (p[0] !== 'fb' || !p[1]) fbForm = null;
  openSwipe = null; sw = null;
  if (ui.grpPick && ui.grpPick.key !== location.hash) ui.grpPick = null;
  app.innerHTML = html + (ui.picker ? viewPicker() : '') + (ui.grpPick ? viewGroupPick() : '') + (ui.newEx ? viewNewEx() : '') + (ui.sync ? viewSync() : '') + (ui.help ? viewHelp() : '') + (ui.hist ? viewHist() : '') + (ui.adopt ? viewAdopt() : ui.strava ? viewStrava() : ui.exportPrompt ? viewExportPrompt() : '');
  loadPhotos(app);
  if (ui.help) afterRender.push(showVersion);
  afterRender.push(() => { tlList = null; updateTimeline(); });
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
    <span class="hbtns"><button class="hbtn help-btn" data-act="openHelp" title="Helpcenter" aria-label="Helpcenter zu dieser Seite"><svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true"><circle cx="12" cy="12" r="9" fill="none" stroke="currentColor" stroke-width="2"/><path d="M12 7v6.5" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"/><circle cx="12" cy="16.8" r="1.3" fill="currentColor"/></svg></button>${fb ? '<button class="hbtn fb-btn" data-act="openFb" title="Feedback" aria-label="Feedback geben"><svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true"><path d="M4 5h16v11H9l-4 4v-4H4z" fill="none" stroke="currentColor" stroke-width="2" stroke-linejoin="round"/></svg></button>' : ''}${saveBadge()}</span>
  </header>`;
}
const thumb = ex => `<span class="thumb" ${ex.photo ? `data-photo="${esc(ex.photo)}"` : ''}><span>${esc((ex.name[0] || '?').toUpperCase())}</span></span>`;
const exRow = (ex, href, right = '') =>
  `<a class="row" href="${href}">${thumb(ex)}<span class="row-name">${esc(ex.name)}${ex.type === 'bw' ? '<small class="tag">Körpergewicht</small>' : ''}</span>${right}<span class="chev">›</span></a>`;
// Element mit „nach links wischen → Löschen“ (handle = nur aus diesem Bereich wischbar)
const swipeWrap = (inner, kind, attrs = '', handle = '', label = 'Löschen') =>
  `<div class="swipe" data-kind="${kind}" ${attrs}${handle ? ` data-handle="${handle}"` : ''}><button class="swipe-del" data-act="swipeDel" tabindex="-1">${label}</button>${inner}</div>`;
const notFound = () => `${header('Nicht gefunden', { back: '#/' })}<main><p class="empty">Dieser Eintrag existiert nicht mehr.</p></main>`;

// ---------- Sync-Knopf oben rechts: Auswahl als Bottom-Sheet über der aktuellen Seite
function viewSync() {
  const dirty = !!localStorage.getItem(LS.dirty);
  return `<div class="backdrop" data-act="closeSync"></div>
  <div class="sheet" role="dialog" aria-label="Daten">
    <div class="sheet-head"><h3>Daten</h3><button class="icon-btn" data-act="closeSync" aria-label="Schließen">✕</button></div>
    <p class="muted sheet-note">${lastExportText()}${dirty ? '<br><b class="warn">Nicht gesichert</b>' : ''}</p>
    <button class="btn primary" data-act="syncExport">Sichern</button>
    <label class="btn">Laden<input type="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" data-bind="importFile" hidden></label>
  </div>`;
}
// ---------- Hilfe („!“ oben rechts): erklärt kurz die aktuelle Seite. Bei jeder Änderung an der App mitpflegen!
const DROP_HELP = '„+ Drop“ hängt einen Dropsatz an: jeder Drop halbiert das Gewicht davor, also 1. Drop die Hälfte des Satzes, 2. Drop die Hälfte des 1. Drops. −/+ ändert das Gewicht um 2,5 kg, die Wiederholungen sind immer die des Satzes. Nach links wischen über die Drop-Zeile löscht ihn.';
// Begriffe: stehen in jedem Helpcenter-Fenster unten
const TL_HELP = 'Lange Listen (ab 8 Einträgen) haben links eine <b>Zeitleiste</b>: Griff anfassen und ziehen springt schnell durch die Liste (Anfangsbuchstabe bzw. Monat und Datum groß in der Mitte), Antippen der Leiste springt direkt an die Stelle.';
const HIST_HELP ='<b>Korrigieren:</b> Einen Punkt im Graph antippen, dann das Fenster mit › antippen. Es öffnet die Sätze dieses Tages (Gewicht, Wiederholungen, Drops; Wischen löscht einen Satz, alle weg = Eintrag löschen), „Speichern“ übernimmt. Ein automatisch gesetztes Max wird dabei neu berechnet.';
const HELP_TERMS = `<ul class="help-terms">
  <li><b>Supersatz:</b> zwei oder mehr Übungen ohne Pause im Wechsel. Eine Runde = je ein Satz jeder Übung, erst danach kommt die Pause.</li>
  <li><b>Pyramide:</b> die Wiederholungen steigen Satz für Satz um 1 bis zur Spitze und fallen dann wieder (z. B. 1, 2, 3, 2, 1). Das Gewicht bleibt gleich.</li>
  <li><b>Dropsatz (Drop):</b> direkt nach einem Satz ohne Pause mit weniger Gewicht weitermachen, bis zur Erschöpfung.</li>
</ul>`;
const HELP_TOP = 'Oben rechts: <b>!</b> öffnet dieses Helpcenter, die <b>Sprechblase</b> das Feedback, der runde Knopf zeigt, ob alles gesichert ist (grüner ✓ / rotes ✕). Antippen öffnet Sichern und Laden. Ganz unten steht die Version der App.';
function helpContent() {
  const { parts: p } = route();
  const li = a => `<ul>${a.map(x => `<li>${x}</li>`).join('')}</ul>`;
  if (p[0] === 'fb' && p[1]) return ['Du befindest dich auf der Seite <b>Feedback-Eintrag</b>. Hier schreibst oder änderst du einen Eintrag.', li([
    'Überschrift ist Pflicht, die Beschreibung ist optional.',
    'Seite, Datum und Uhrzeit werden automatisch gespeichert.',
    '„Speichern“ übernimmt den Eintrag, „Feedback löschen“ entfernt ihn.'])];
  if (p[0] === 'fb') return ['Du befindest dich auf der <b>Feedback-Seite</b>. Hier sammelst du Ideen und Fehler zur App.', li([
    '„+ Feedback“ legt einen neuen Eintrag an. Die App merkt sich, von welcher Seite du kamst.',
    TL_HELP,
    'Antippen öffnet einen Eintrag zum Bearbeiten.',
    'Nach links wischen → „Löschen“ (z. B. wenn erledigt).',
    'Beim Sichern landen die Einträge im Blatt „Feedback“ der Excel.'])];
  if (p[0] === 'tr' && p[2] === 'g') {
    const run = draft()?.trainingId === p[1], t = trById(p[1]), g = trGroups(t).find(x => x.id === p[3]);
    const pyr = !!g && g.ex.some(x => trPyr(t)[x]);
    return ['Du befindest dich auf der <b>Supersatz-Seite</b>. Die Übungen eines Supersatzes machst du ohne Pause im Wechsel: Runde 1 = Satz 1 jeder Übung, Runde 2 = Satz 2 usw.', li([
      run ? 'Das Training läuft: Werte eintragen. Graue Werte sind vom letzten Mal und werden beim Beenden gespeichert, wenn du nichts änderst.'
        : 'Das Training läuft nicht: Die Werte sind gesperrt, du planst Runden, Satzschema und Dropsätze.',
      'Satzschema „Normal | Pyramide“ gilt für den ganzen Supersatz in diesem Training.',
      ...(pyr ? [
        'Pyramide: Runde 1 hat 1 Wiederholung, Runde 2 hat 2 usw. bis zur Spitze und wieder zurück (z. B. 1 … 7 … 1). Die Spitze gibt es nur einmal.',
        'Das Diagramm zeigt je Runde die Wiederholungen, jede Übung in eigener Farbe (Legende darunter).',
        '„Spitze −/+“ ändert die höchste Wiederholungszahl um 1, das sind 2 Runden mehr oder weniger.',
        'Im Kasten darunter steht je Übung eine Karte. Bei Gewichtsübungen legst du dort einmalig das Gewicht für alle Runden fest, „+ Drop“ hängt Dropsätze nach der letzten Runde an.',
        DROP_HELP,
      ] : [
        'Jede Runde steht in einem farbigen Kasten, darin je Übung eine Satzkarte.',
        '„+ Runde“ hängt bei allen Übungen eine Runde an.',
        '„Runde …“ lange drücken und ziehen verschiebt eine Runde, nach links wischen über „Satz …“ löscht einen Satz.',
        'Löschst du den letzten Satz einer Übung, wird sie aus dem Supersatz genommen und steht wieder einzeln im Training (bleiben weniger als 2 Übungen, löst sich der Supersatz auf).',
      ]),
      run ? 'Änderungen an Runden, Satzschema und Supersatz gelten nur für diese Einheit. Beim Beenden fragt die App, ob sie ins Training übernommen werden.'
        : 'Was du hier planst, wird sofort dauerhaft für dieses Training gespeichert.',
      'Der Übungsname öffnet die Übersicht der Übung (Highlights, Graph, Fotos).',
      'Zurück geht es mit ‹ oben links.'])];
  }
  if ((p[0] === 'tr' && p[2] === 'ex') || p[0] === 'ex') {
    const ex = exById(p[0] === 'ex' ? p[1] : p[3]), bw = ex?.type === 'bw', m = cur?.mode;
    const t = p[0] === 'tr' ? trById(p[1]) : null, py = !!(t && ex && trPyr(t)[ex.id]);
    const sets = py ? [
      'Satzschema Pyramide: Satz 1 hat 1 Wiederholung, Satz 2 hat 2 usw. bis zur Spitze und wieder zurück (z. B. 1 … 5 … 1). Das Diagramm zeigt die Wiederholungen je Satz.',
      '„Spitze −/+“ ändert die höchste Wiederholungszahl um 1, das sind 2 Sätze mehr oder weniger.',
      ...(bw ? [] : ['In der Karte „Pyramide“ legst du einmalig das Gewicht für alle Sätze fest. „+ Drop“ hängt Dropsätze nach dem letzten Satz an.', DROP_HELP]),
    ] : [
      bw ? 'Je Satz trägst du die Wiederholungen ein (−/+ zählt schnell hoch oder runter).'
        : 'Je Satz trägst du Gewicht und Wiederholungen ein, „% vom Max“ rechnet die App aus. −/+ ändert die Wiederholungen.',
      '„+ Satz“ hängt unten einen Satz an (mit den Werten des letzten Satzes).',
      'Kopfzeile „Satz …“ lange drücken und ziehen verschiebt, nach links wischen löscht den Satz.',
      ...(bw ? [] : [DROP_HELP]),
    ];
    const scheme = 'Satzschema „Normal | Pyramide“ gilt nur für dieses Training.';
    const chart = 'Der Graph zeigt nur die Werte dieses Trainings.';
    if (m === 'training') return ['Du befindest dich auf der <b>Übungsseite</b> im laufenden Training.', li([
      scheme, ...sets,
      'Graue Werte sind vom letzten Mal (bevorzugt aus diesem Training). Gespeichert wird bei „Training beenden“: alles Eingetragene und bei geöffneten Übungen auch die grauen Werte. Die Übung bekommt dann in der Trainingsliste einen grünen ✓.',
      'Satzanzahl, Satzschema und Dropsätze ändern sich hier nur für diese Einheit. Beim Beenden fragt die App, ob sie ins Training übernommen werden.',
      ...(bw ? [] : ['Ist ein Satz schwerer als dein Max, hebt die App das Max automatisch an.']),
      chart, 'Zurück zum Training geht es mit ‹ oben links.'])];
    if (m === 'single') return ['Du befindest dich auf der <b>Übungsseite</b> bei „Einzeln erfassen“ (ohne Training).', li([
      ...sets, 'Graue Werte sind vom letzten Mal.', '„Speichern“ schreibt die Werte (auch die grauen) unter „Einzeln“ in die Excel-Daten, „Abbrechen“ verwirft sie.'])];
    if (m === 'plan') return ['Du befindest dich auf der <b>Übungsseite</b> in der Planung eines Trainings. Sie sieht aus wie im laufenden Training, die Werte sind aber gesperrt.', li([
      scheme, ...(py ? sets : ['Satzanzahl planen: „+ Satz“ hängt an, nach links wischen löscht.',
        ...(bw ? [] : ['„+ Drop“ plant einen Dropsatz nach diesem Satz, nach links wischen über die Drop-Zeile entfernt ihn.'])]),
      'Satzanzahl, Satzschema und Dropsätze gelten nur für dieses Training und werden sofort dauerhaft gespeichert.',
      'Die Werte trägst du ein, sobald das Training läuft.', chart, 'Zurück zum Training geht es mit ‹ oben links.'])];
    if (t) return ['Du befindest dich auf der <b>Übungsseite</b> einer Übung aus einem Supersatz. Sie zeigt nur die Übersicht, Sätze und Satzschema stellst du auf der Supersatz-Seite ein.', li([
      `Highlights: ${bw ? 'meiste Wiederholungen' : 'Max-Gewicht, schwerster Satz'} und Anzahl Trainings.`,
      chart + ` Der Umschalter wechselt ${bw ? 'Max. Wiederholungen | Summe' : 'Gewichtsverlauf | Gesamtgewicht'}.`,
      HIST_HELP, 'Fotos & Videos: „Aufnehmen“ oder „Hochladen“.', 'Zurück zum Supersatz geht es mit ‹ oben links.'])];
    return ['Du befindest dich auf der <b>Übungsseite</b>. Sie zeigt die Übersicht einer Übung.', li([
      'Doppeltipp auf den Namen benennt die Übung um.',
      `Highlights: ${bw ? 'meiste Wiederholungen' : 'Max-Gewicht, schwerster Satz'} und Anzahl Trainings.`,
      `Graph: Umschalter oben wechselt ${bw ? 'Max. Wiederholungen | Summe' : 'Gewichtsverlauf | Gesamtgewicht'}, darunter Auswahl nach Training. Der Schieberegler „Zeitraum“ wählt zwischen dem letzten Monat (rechts) und allem (ganz links). Antippen zeigt die Werte eines Tages.`,
      HIST_HELP,
      'Fotos & Videos: „Aufnehmen“ oder „Hochladen“, Antippen öffnet die Vollbild-Ansicht (★ macht ein Foto zum Übungsbild).',
      '„Einzeln erfassen“ ganz unten trägt Werte ohne Training ein.'])];
  }
  if (p[0] === 'tr' && p[1]) {
    const run = draft()?.trainingId === p[1];
    return ['Du befindest dich auf der <b>Trainingsseite</b>. Ein Training ist eine Sammlung von Übungen in fester Reihenfolge.', li([
      run ? 'Das Training läuft: Übung antippen, Werte eintragen. Gespeichert werden nur Übungen mit grünem ✓ (eine Übung bekommt ihn, sobald sie Werte hat: eingetragene oder, nach dem Öffnen, die grauen vom letzten Mal). Ohne ✓ wird nichts gespeichert. „Training beenden“ speichert, „Abbrechen“ verwirft alles.'
        : '„Training starten“ beginnt eine Einheit. Ohne laufendes Training planst du hier dauerhaft: Übungen, Reihenfolge, Supersätze und je Übung Satzanzahl, Satzschema und Dropsätze.',
      'Jede Übung zeigt ihre Satzzahl, ggf. „Pyramide“.',
      'Satzanzahl, Satzschema und Dropsätze gelten <b>nur für dieses Training</b>. Dieselbe Übung kann in einem anderen Training andere Sätze haben.',
      'Doppeltipp auf den Namen benennt um, ✎ neben der Beschreibung ändert sie.',
      '„+ Übung“ hängt unten eine an (in der Auswahl links die Buchstaben-Leiste zum Springen). Lange drücken und ziehen verschiebt sie an die gewünschte Stelle.',
      'Nach links wischen → „Entfernen“ nimmt eine Übung aus dem Training.',
      '„Supersatz bilden“ verbindet Übungen, die du ohne Pause im Wechsel machst (farbiger Kasten, Antippen öffnet die Supersatz-Seite, Wischen → „Trennen“).',
      ...(run ? ['Im laufenden Training gelten alle Änderungen (Übungen, Reihenfolge, Supersätze, Satzanzahl, Satzschema, Dropsätze) nur für diese Einheit. Nach „Training beenden“ fragt die App, ob das Training so übernommen werden soll.', 'Danach zeigt die Karte „Für Strava“ das Training als Text (nur Übungen mit grünem ✓). „Kopieren“ und in Strava bei einer Aktivität „Krafttraining“ in die Beschreibung einfügen.'] : [])])];
  }
  return ['Du befindest dich auf der <b>Startseite</b>. Von hier erreichst du alle Trainings und Übungen.', li([
    '<b>Trainings</b> sind Sammlungen von Übungen. Antippen öffnet ein Training, dort startest du es. „+ Training“ legt ein neues an.',
    '<b>Übungen</b> stehen alphabetisch darunter, mit Suche. Antippen zeigt Highlights, Graph und Fotos. „+ Übung“ fragt nach dem Typ (Gewicht oder Körpergewicht).',
    TL_HELP,
    'Nach links wischen → „Löschen“ (bei Trainings bleiben die Übungen erhalten).',
    'Alle Daten liegen auf diesem Handy. Der runde Knopf oben rechts öffnet „Daten“: „Sichern“ speichert sie als Excel über das Teilen-Menü (Ort frei wählbar), „Laden“ holt sie zurück.',
    'Namen änderst du überall per Doppeltipp.'])];
}
function viewHelp() {
  const [intro, body] = helpContent();
  return `<div class="backdrop" data-act="closeHelp"></div>
  <div class="sheet help" role="dialog" aria-label="Helpcenter">
    <div class="sheet-head"><h3>Helpcenter</h3><button class="icon-btn" data-act="closeHelp" aria-label="Schließen">✕</button></div>
    <p>${intro}</p>${body}
    <h4>Begriffe</h4>${HELP_TERMS}
    <p class="muted sheet-note">${HELP_TOP}</p>
    <p class="muted sheet-note" id="appver"></p>
  </div>`;
}
// Versionsnummer = Name des Caches des Service Workers (sw.js, VERSION)
function showVersion() {
  const el = $('#appver'); if (!el || !window.caches) return;
  caches.keys().then(k => { const v = k.filter(x => /^fn-v\d+$/.test(x)).sort((a, b) => parseInt(b.slice(4)) - parseInt(a.slice(4)))[0]; if (v && $('#appver')) $('#appver').textContent = `Version ${v.slice(3)}`; }).catch(() => {});
}
// ---------- Nach dem Training: geänderten Aufbau ins Training übernehmen?
// Vergleicht die Einheit mit dem Training; null = nichts geändert
function structDiff(t, d) {
  const ids = sessionExIds(t, d), old = t.exercises.filter(id => exById(id));
  const nm = id => esc(exById(id)?.name || '');
  const lines = [], sets = {}, drops = {}, base = { sets: {}, drops: {} };
  const added = ids.filter(x => !old.includes(x)), removed = old.filter(x => !ids.includes(x));
  if (added.length) lines.push(`Neu: ${added.map(nm).join(', ')}`);
  if (removed.length) lines.push(`Entfernt: ${removed.map(nm).join(', ')}`);
  if (ids.filter(x => old.includes(x)).join() !== old.filter(x => ids.includes(x)).join()) lines.push('Reihenfolge geändert');
  const trim = a => { const b = a.slice(); while (b.length && !b[b.length - 1]) b.pop(); return b.join('/'); };
  for (const id of ids) {
    const e = d.ex[id], ex = exById(id); if (!e?.sets?.length) continue;
    const isNew = added.includes(id), b = newEntry(ex, t.id), cnt = dropCounts(e);
    if (isNew) { sets[id] = e.sets.length; if (ex.type === 'weight' && cnt.some(Boolean)) drops[id] = cnt; continue; }
    if (e.sets.length !== b.sets.length) {
      sets[id] = e.sets.length; base.sets[id] = b.sets.length;
      lines.push(`${nm(id)}: ${b.sets.length} → ${e.sets.length} ${e.sets.length === 1 ? 'Satz' : 'Sätze'}`);
    }
    if (ex.type === 'weight' && trim(cnt) !== trim(dropCounts(b))) {
      drops[id] = cnt; base.drops[id] = dropCounts(b);
      lines.push(`${nm(id)}: Dropsätze geändert`);
    }
  }
  const groups = d.groups || t.groups || [], pyr = d.pyr || t.pyr || {};
  const gKey = g => g.ex.slice().sort().join('+');
  const gNew = groups.map(gKey), gOld = (t.groups || []).map(gKey);
  const gName = k => k.split('+').filter(x => exById(x)).map(nm).join(' + ');
  const onlyNew = gNew.filter(k => !gOld.includes(k));
  gOld.filter(k => !gNew.includes(k)).forEach(k => {
    const o = k.split('+'), sub = onlyNew.find(n => n.split('+').every(x => o.includes(x))); // Supersatz verkleinert
    if (sub) { onlyNew.splice(onlyNew.indexOf(sub), 1); lines.push(`Aus Supersatz genommen: ${gName(o.filter(x => !sub.split('+').includes(x)).join('+'))}`); }
    else lines.push(`Supersatz getrennt: ${gName(k)}`);
  });
  onlyNew.forEach(k => lines.push(`Neuer Supersatz: ${gName(k)}`));
  ids.forEach(id => { if (!!pyr[id] !== !!t.pyr?.[id]) lines.push(`${nm(id)}: ${pyr[id] ? 'Pyramide' : 'Normal statt Pyramide'}`); });
  if (!lines.length) return null;
  return { trId: t.id, ids, sets, drops, groups: structuredClone(groups), pyr: structuredClone(pyr), lines, base };
}
// „Nur heute“ soll ehrlich sein: Satzanzahl und Drops vom Start festhalten,
// sonst käme beim nächsten Mal über „wie beim letzten Mal“ doch die geänderte Zahl
function pinPlan(t, a) {
  let ch = false;
  t.sets ||= {}; t.drops ||= {};
  for (const [id, n] of Object.entries(a.base.sets)) if (!(t.sets[id] > 0)) { t.sets[id] = n; ch = true; }
  for (const [id, cnt] of Object.entries(a.base.drops)) if (!t.drops[id]) { t.drops[id] = cnt; ch = true; }
  if (ch) saveTrainings();
}
function viewAdopt() {
  return `<div class="backdrop"></div>
  <div class="sheet" role="dialog" aria-label="Training anpassen">
    <div class="sheet-head"><h3>Training anpassen?</h3></div>
    <button class="btn primary" data-act="adoptYes">Übernehmen</button>
    <button class="btn" data-act="adoptNo">Nur heute</button>
  </div>`;
}
// ---------- Nach dem Training: Text für Strava (in die Beschreibung einer Krafttraining-Aktivität)
// Nur was gespeichert wird (Übungen mit grünem Haken), je Übung eine Zeile; muss vor dem Löschen des Entwurfs laufen
function stravaSets(ex, rows) {
  const bw = ex.type !== 'weight', main = rows.filter(r => !r.drop);
  const drops = s => rows.filter(r => r.drop && r.set === s.set).map(r => fmtNum(r.weight));
  if (!main.length) return '';
  if (main.every(s => !drops(s).length && s.reps === main[0].reps && s.weight === main[0].weight))
    return bw ? `${main.length} × ${main[0].reps} Wdh.` : `${main.length} × ${main[0].reps} × ${fmtNum(main[0].weight)} kg`;
  if (bw) return `${main.map(s => s.reps).join(' / ')} Wdh.`;
  if (!main.some(s => drops(s).length)) return `${main.map(s => `${s.reps}×${fmtNum(s.weight)}`).join(' / ')} kg`;
  return main.map(s => { const dr = drops(s); return `${s.reps}×${fmtNum(s.weight)} kg${dr.length ? ` (Drops ${dr.join(' / ')} kg)` : ''}`; }).join(', ');
}
function stravaText(t, d, name, now) {
  const ids = t ? sessionExIds(t, d) : Object.keys(d.ex).filter(exById);
  const pyr = t ? trPyr(t) : {};
  const setsOf = id => { const ex = exById(id), e = d.ex[id]; return e ? stravaSets(ex, entryRows(ex, e, '', '', '', true).rows.filter(r => r.set !== 'Max')) : ''; };
  const label = id => `${exById(id).name}${pyr[id] ? ' (Pyramide)' : ''}`;
  const min = d.start ? Math.round((now - d.start) / 60000) : 0;
  const lines = [`${name} – ${now.toLocaleDateString('de-DE', { day: '2-digit', month: '2-digit', year: 'numeric' })}${min > 0 ? `, ${min} min` : ''}`];
  for (const b of (t ? trBlocks(t, ids) : ids.map(x => ({ ids: [x] })))) {
    const done = b.ids.map(id => [id, setsOf(id)]).filter(([, s]) => s);
    if (!done.length) continue;
    if (b.group && done.length > 1) {
      // keine Rundenzahl: Strava würde sie mit den Sätzen der Übungen multiplizieren
      lines.push(`Supersatz ${done.map(([id]) => exById(id).name).join(' + ')}`);
      done.forEach(([id, s]) => lines.push(`  ${label(id)}: ${s}`));
    } else done.forEach(([id, s]) => lines.push(`${label(id)}: ${s}`));
  }
  return lines.length > 1 ? lines.join('\n') : '';
}
function viewStrava() {
  return `<div class="backdrop"></div>
  <div class="sheet" role="dialog" aria-label="Für Strava">
    <div class="sheet-head"><h3>Für Strava</h3><button class="icon-btn" data-act="stravaDone" aria-label="Schließen">✕</button></div>
    <textarea class="strava-text" readonly rows="8">${esc(ui.strava)}</textarea>
    <button class="btn primary" data-act="stravaCopy">Kopieren</button>
    <button class="btn" data-act="stravaDone">Fertig</button>
  </div>`;
}
// ---------- Nach dem Training: Daten sichern?
function viewExportPrompt() {
  return `<div class="backdrop" data-act="closeExport"></div>
  <div class="sheet" role="dialog" aria-label="Daten sichern">
    <div class="sheet-head"><h3>Daten sichern?</h3><button class="icon-btn" data-act="closeExport" aria-label="Schließen">✕</button></div>
    <button class="btn primary" data-act="export">Sichern</button>
    <button class="btn" data-act="closeExport">Später</button>
  </div>`;
}

// ---------- Startseite
function homeExList() {
  const q = ui.homeSearch.trim().toLowerCase();
  const list = sortByName(state.model.exercises).filter(e => e.name.toLowerCase().includes(q));
  if (!list.length) return `<p class="empty">${state.model.exercises.length ? 'Keine Übung gefunden.' : 'Noch keine Übungen.'}</p>`;
  return list.map(ex => swipeWrap(exRow(ex, `#/ex/${ex.id}`), 'ex', `data-id="${ex.id}" data-tl-key="${esc(ex.name)}" data-tl-title="${esc(ex.name)}"`)).join('');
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
      <button class="btn add" data-act="newTr">+ Training</button>
    </section>
    <section>
      <h2>Übungen</h2>
      <input class="search" type="search" placeholder="Übung suchen…" data-bind="homeSearch" value="${esc(ui.homeSearch)}">
      <div id="exlist" data-tl="alpha">${homeExList()}</div>
      <button class="btn add" data-act="newEx">+ Übung</button>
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
    ids = ids.flatMap(x => { const g = x.startsWith('g:') && trGroups(t).find(gr => `g:${gr.id}` === x); return g ? sess.filter(id => g.ex.includes(id)) : [x]; });
  }
  const d = draft();
  // im laufenden Training nur für diese Einheit (Übernahme ins Training wird beim Beenden gefragt)
  if (d && d.trainingId === trId) { d.order = ids; saveDraft(d); return; }
  const perm = ids.filter(x => t.exercises.includes(x));
  t.exercises = [...perm, ...t.exercises.filter(x => !perm.includes(x))];
  saveTrainings();
}
function viewTraining(id) {
  const t = trById(id);
  if (!t) return notFound();
  const d = draft();
  const running = d && d.trainingId === id;
  const other = d && !running ? trById(d.trainingId) : null;
  const ids = sessionExIds(t, d);
  const isDone = exId => running && entrySaves(exById(exId), d.ex[exId]);
  const rows = trBlocks(t, ids).map(b => {
    const nSets = exId => running && d.ex[exId] ? d.ex[exId].sets.length : defaultSetCount(exById(exId), id);
    const right = exId => (running && !t.exercises.includes(exId) ? '<small class="tag">neu</small>' : '') + `<small class="tag">${nSets(exId)} ${nSets(exId) === 1 ? 'Satz' : 'Sätze'}</small>` + (trPyr(t)[exId] ? '<small class="tag">Pyramide</small>' : '')
      + (isDone(exId) ? '<span class="check" title="bearbeitet">✓</span>' : '');
    if (b.group) { // Supersatz: normale Zeilen in einem leicht farbigen Kasten, Antippen öffnet die Rundenansicht
      const g = b.group;
      return swipeWrap(`<div class="grp-box">${b.ids.map(x => exRow(exById(x), `#/tr/${id}/g/${g.id}`, right(x))).join('')}</div>`, 'grp', `data-id="g:${g.id}"`, '', 'Trennen');
    }
    const exId = b.ids[0];
    return swipeWrap(exRow(exById(exId), `#/tr/${id}/ex/${exId}`, right(exId)), 'trex', `data-id="${exId}"`, '', 'Entfernen');
  }).join('') || '<p class="empty">Diesem Training sind noch keine Übungen zugeordnet.</p>';
  const free = ids.filter(x => !groupOf(t, x, ids)).length;
  const listBtns = `<div class="set-btns">
      <button class="btn grp-btn" data-act="openGroup" ${free > 1 ? '' : 'disabled'}>Supersatz bilden</button>
      <button class="btn add" data-act="openPicker" data-pos="${ids.length}">+ Übung</button>
    </div>`;
  let actions;
  if (running) {
    actions = `<button class="btn primary" data-act="finish">Training beenden</button>
      <button class="btn danger-outline" data-act="abort">Abbrechen</button>`;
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
    ${listBtns}
    <div class="actions">${actions}</div>
  </main>`;
}
const autoGrow = ta => { ta.style.height = 'auto'; ta.style.height = `${ta.scrollHeight + 2}px`; };
// Supersatz einer Übung (nur wenn mindestens 2 seiner Übungen in dieser Einheit vorkommen)
function groupOf(t, exId, ids) {
  const g = trGroups(t).find(gr => gr.ex.includes(exId));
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
    <div class="sheet-list">${list.map(x => { const ex = exById(x); return `<label class="row check-row">${thumb(ex)}<span class="row-name">${esc(ex.name)}</span>
      <input type="checkbox" data-bind="grpSel" value="${x}" ${ui.grpPick.sel.includes(x) ? 'checked' : ''}></label>`; }).join('')}</div>
    <button class="btn primary" data-act="makeGroup">Verbinden</button>
  </div>`;
}
// ---------- Supersatz: alle Übungen der Gruppe nach Runden
function viewGroup(trId, gid) {
  const t = trById(trId);
  const g = t && trGroups(t).find(x => x.id === gid);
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
  // ohne laufendes Training: gleiche Ansicht, Runden planbar, Werte gesperrt
  cur = { mode: running ? 'training' : 'plan', trId, items, order: ids };
  // Satzschema gilt für den ganzen Supersatz (ein Schalter); Stufen je Übung
  const pyr = ids.some(x => trPyr(t)[x]);
  if (pyr && ids.some(x => !trPyr(t)[x])) editStruct(t, s => ids.forEach(x => { s.pyr[x] ||= {}; }));
  return `${header('Supersatz', { back: `#/tr/${trId}` })}
  <main class="exercise editing">
    <p class="grp-names">${ids.map(x => esc(exById(x).name)).join(' <span class="muted">+</span> ')}</p>
    ${running ? '<p class="pill">Training läuft</p>' : ''}
    ${pyr ? `<div id="pyr">${pyrHTML()}</div>`
      : `<div id="rounds" data-setsort="rounds">${roundsHTML()}</div>
    <button class="btn add" data-act="addRound">+ Runde</button>`}
    ${schemeSwitch(pyr, 'grpScheme')}
  </main>`;
}
// ---------- Pyramide: immer hin und zurück mit einfacher Spitze (1, 2 … Spitze … 2, 1), Gewicht einmalig je Übung
// Satz-/Rundenzahl ist immer ungerade: Spitze n Wdh. = 2n − 1 Sätze
const pyrPeak = n => Math.ceil(n / 2);
const schemeSwitch = (on, act) => `<div class="card-flat scheme">
    <div class="scheme-head"><span class="muted">Satzschema</span></div>
    <div class="seg-switch">
      <button class="${on ? '' : 'on'}" data-act="${act}" data-v="n">Normal</button>
      <button class="${on ? 'on' : ''}" data-act="${act}" data-v="p">Pyramide</button>
    </div>
  </div>`;
// Satzzahl auf n bringen; Dropsätze gibt es in der Pyramide nur nach dem letzten Satz
function pyrResize(c, n) {
  const sets = c.entry.sets;
  const dr = sets.map(s => s.drops).filter(d => d?.length).pop();
  sets.forEach(s => delete s.drops);
  while (sets.length < n) addSetTo(c);
  sets.length = Math.max(1, n);
  if (dr) sets[sets.length - 1].drops = dr;
}
// alle Übungen der Seite auf dieselbe ungerade Satzzahl bringen
function pyrNormalize(its) {
  const m = Math.max(1, ...its.map(c => c.entry.sets.length)), n = m % 2 ? m : m + 1;
  let ch = false;
  for (const c of its) {
    const s = c.entry.sets, need = s.length !== n || s.slice(0, -1).some(x => x.drops?.length);
    if (need) { pyrResize(c, n); ch = true; }
  }
  return ch;
}
function pyrHTML() {
  const its = curItems(), grp = !!cur.items, ed = valuesEditable();
  if (pyrNormalize(its)) persistEntry();
  const n = its[0].entry.sets.length, peak = pyrPeak(n);
  const cards = its.map((c, k) => pyrCard(c, k, ed, grp)).filter(Boolean).join('');
  return `<div class="card-flat pyr-chart">
      <div class="pyr-svg-wrap">${pyrChartSVG(its)}</div>
      ${grp ? `<div class="pyr-legend">${its.map((c, k) => `<span><i class="sw s${k % 4 + 1}"></i>${esc(c.ex.name)}</span>`).join('')}</div>` : ''}
      <div class="pyr-step pyr-count"><span class="muted">Spitze (Wdh.) <small>· ${n} ${grp ? (n === 1 ? 'Runde' : 'Runden') : (n === 1 ? 'Satz' : 'Sätze')}</small></span>
        <button class="step sm" data-act="pyrSets" data-d="-1" ${peak <= 1 ? 'disabled' : ''} aria-label="Spitze niedriger">−</button>
        <b class="pyr-n">${peak}</b>
        <button class="step sm" data-act="pyrSets" data-d="1" aria-label="Spitze höher">+</button></div>
    </div>
    ${cards ? (grp ? `<div class="grp-box pyr-box">${cards}</div>` : cards) : ''}`;
}
// Karte je Übung: nur das Gewicht (gilt für alle Sätze) und Drops nach dem letzten Satz
function pyrCard(c, k, ed, grp) {
  const { ex, entry } = c, s = entry.sets[0], inf = setInfo(ex, entry, 0), wt = ex.type === 'weight';
  if (!wt && !grp) return ''; // Körpergewicht ohne Supersatz: nichts einzustellen
  const last = entry.sets.length - 1, drops = entry.sets[last].drops || [], dis = ed ? '' : 'disabled', st = cur.mode !== 'view';
  return `<div class="set pyr-card" data-ex="${ex.id}" data-i="0">
    <div class="set-head">${grp ? `<span class="sw s${k % 4 + 1}"></span><a class="round-ex" href="#/tr/${cur.trId}/ex/${ex.id}">${esc(ex.name)} <span class="chev">›</span></a>` : '<strong>Pyramide</strong>'}
      ${st && wt ? `<button class="chip" data-act="addDrop" data-i="${last}">+ Drop</button>` : ''}
    </div>
    ${wt ? `<div class="weight-row">
      <label class="field inline"><span>Gewicht (kg)</span>
        <input inputmode="decimal" autocomplete="off" data-bind="w" data-i="0" value="${esc(s.w ?? '')}" placeholder="${inf.ph?.weight != null ? fmtNum(inf.ph.weight) : ''}" ${dis}></label>
      <span class="pct" data-pct="0">${pctText(ex, entry, inf.weight)}</span>
    </div>` : ''}
    ${drops.length ? `<div class="drops set" data-ex="${ex.id}" data-i="${last}"><small class="muted">Nach Satz ${last + 1}</small>${drops.map((_, j) => dropRow(ex, entry, last, j, ed, st)).join('')}</div>` : ''}
  </div>`;
}
// Pyramiden-Diagramm: x = Sätze, y = Wiederholungen (Zahl über dem Balken); Supersatz = ein Balken je Übung in eigener Farbe
function pyrChartSVG(its) {
  const n = Math.max(1, ...its.map(c => c.entry.sets.length)), m = its.length;
  const data = its.map(c => c.entry.sets.map((_, i) => setInfo(c.ex, c.entry, i)));
  const maxR = Math.max(1, ...data.flat().map(d => d.reps || 0));
  // feste Breite (passt aufs iPhone); bei vielen Sätzen werden Balken schmaler und Beschriftungen knapper
  const W = 320, many = n > 6, top = 16, H = 92, base = top + H, padL = 4, padR = 4;
  const slot = (W - padL - padR) / n;
  const inner = Math.min(slot - Math.max(3, slot * 0.22), m > 1 ? m * 18 : 30);
  const gap = m > 1 ? Math.min(3, inner * 0.08) : 0, bw = (inner - (m - 1) * gap) / m;
  const Ht = base + 18;
  const x0 = i => padL + i * slot + (slot - inner) / 2, f1 = v => Math.round(v * 10) / 10;
  let g = `<line class="pyr-axis" x1="${padL}" x2="${W - padR}" y1="${base}" y2="${base}"/>`;
  for (let i = 0; i < n; i++) {
    const cxm = f1(x0(i) + inner / 2);
    g += `<text class="pyr-x" x="${cxm}" y="${base + 12}">${many ? i + 1 : `Satz ${i + 1}`}</text>`;
    let topY = base;
    its.forEach((c, k) => {
      const d = data[k][i]; if (!d) return;
      const x = f1(x0(i) + k * (bw + gap)), h = Math.round((d.reps || 0) / maxR * H), y = base - h, r = Math.min(3, h, bw / 2), b = f1(bw);
      topY = Math.min(topY, y);
      if (h > 0) g += `<path class="pyr-bar s${k % 4 + 1}${d.changed ? '' : ' ghost'}" d="M${x},${base}V${y + r}Q${x},${y} ${f1(x + r)},${y}H${f1(x + b - r)}Q${f1(x + b)},${y} ${f1(x + b)},${y + r}V${base}Z"><title>${esc(c.ex.name)}, ${m > 1 ? 'Runde' : 'Satz'} ${i + 1}: ${d.reps} Wdh.${d.weight != null && c.ex.type === 'weight' ? ` · ${fmtNum(d.weight)} kg` : ''}</title></path>`;
    });
    g += `<text class="pyr-val" x="${cxm}" y="${topY - 3}">${data[0][i]?.reps ?? ''}</text>`; // alle Übungen einer Runde haben dieselbe Wdh.-Zahl
  }
  return `<svg class="pyr-svg" viewBox="0 0 ${W} ${Ht}" role="img" aria-label="Pyramide: Wiederholungen je ${m > 1 ? 'Runde' : 'Satz'}">${g}</svg>`;
}
const refreshPyrChart = () => { const w = $('#pyr .pyr-svg-wrap'); if (w) w.innerHTML = pyrChartSVG(curItems()); };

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
  return `<div class="backdrop" data-act="closePicker"></div>
  <div class="sheet" role="dialog" aria-label="Übung hinzufügen">
    <div class="sheet-head"><h3>Übung hinzufügen</h3><button class="icon-btn" data-act="closePicker" aria-label="Schließen">✕</button></div>
    <input class="search" type="search" placeholder="Übung suchen…" data-bind="pickSearch" value="${esc(ui.pickSearch)}">
    <div id="picklist" class="sheet-list" data-tl="alpha">${pickList(pickCandidates())}</div>
    <button class="btn add" data-act="newEx">+ Neue Übung</button>
  </div>`;
}
const pickList = list => list.map(ex => `<button class="row" data-act="pick" data-id="${ex.id}" data-tl-key="${esc(ex.name)}" data-tl-title="${esc(ex.name)}">${thumb(ex)}<span class="row-name">${esc(ex.name)}</span><span class="chev">+</span></button>`).join('')
  || '<p class="empty">Keine weiteren Übungen.</p>';

// ---------- Neue Übung: nur der Typ wird einmalig abgefragt, der Name ist danach gleich zum Umbenennen offen
function viewNewEx() {
  return `<div class="backdrop" data-act="closeNewEx"></div>
  <div class="sheet" role="dialog" aria-label="Neue Übung">
    <div class="sheet-head"><h3>Neue Übung</h3><button class="icon-btn" data-act="closeNewEx" aria-label="Schließen">✕</button></div>
    <p class="muted sheet-note">Wie wird die Übung gemessen? Das lässt sich später nicht mehr ändern.</p>
    <button class="btn primary" data-act="createEx" data-type="weight">Gewicht</button>
    <button class="btn" data-act="createEx" data-type="bw">Körpergewicht <small class="muted">· nur Wiederholungen</small></button>
  </div>`;
}
// ---------- Übung ansehen / erfassen
// Seite mit mehreren Übungen (Supersatz) oder einer: cur.items = { exId: { ex, entry } }, sonst cur.ex/cur.entry
const curItems = () => cur?.items ? Object.values(cur.items) : cur ? [cur] : [];
const cx = el => { const c = el.closest('[data-ex]'); return (c && cur.items?.[c.dataset.ex]) || cur; };
const setSel = (c, i) => `.set[data-ex="${c.ex.id}"][data-i="${i}"]`;
// Drop-Zeile: Gewicht mit −/+ (Wiederholungen = die des Satzes); struct = per Wischen löschbar (auch beim Planen), editable = Gewicht änderbar
function dropRow(ex, entry, i, k, editable, struct = editable) {
  const d = entry.sets[i].drops[k], di = dropInfo(ex, entry, i, k);
  // Drops werden immer mit ihrem Satz gespeichert, deshalb sind die Vorschläge dunkel (= übernommen)
  const row = `<div class="drop-row" data-k="${k}">
    <span class="drop-lbl">↳ Drop ${k + 1} <small class="drop-reps">× ${di.reps} Wdh.</small></span>
    <input class="confirmed dw" inputmode="decimal" autocomplete="off" data-bind="dw" data-i="${i}" data-k="${k}" value="${esc(d.w ?? '')}"
      placeholder="${di.ph?.weight != null ? fmtNum(di.ph.weight) : ''}" aria-label="Gewicht Drop ${k + 1} in kg" ${editable ? '' : 'disabled'}>
    <span class="muted drop-unit">kg</span>
    ${editable ? `<button class="step sm" data-act="dropW" data-d="-1" data-i="${i}" data-k="${k}" aria-label="leichter">−</button>
    <button class="step sm" data-act="dropW" data-d="1" data-i="${i}" data-k="${k}" aria-label="schwerer">+</button>` : ''}
  </div>`;
  return struct ? swipeWrap(row, 'drop', `data-i="${i}" data-k="${k}"`) : row;
}
// editable = Werte eintragbar (laufendes Training, Einzelerfassung); struct = Sätze hinzufügen/löschen/verschieben (auch beim Planen)
function setCard(ex, entry, i, editable, struct = editable) {
  const s = entry.sets[i];
  const inf = setInfo(ex, entry, i);
  const drops = s.drops || [];
  const card = `<div class="set" data-ex="${ex.id}" data-i="${i}">
    <div class="set-head"><strong>Satz ${i + 1}</strong>
      ${struct && ex.type === 'weight' ? `<button class="chip" data-act="addDrop" data-i="${i}">+ Drop</button>` : ''}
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
    ${drops.length ? `<div class="drops">${drops.map((_, k) => dropRow(ex, entry, i, k, editable, struct)).join('')}</div>` : ''}
  </div>`;
  // Löschen per Wischen über die Kopfzeile (der Regler darunter wird selbst seitlich gezogen)
  return struct ? swipeWrap(card, 'set',`data-i="${i}" data-ex="${ex.id}"`, '.set-head') : card;
}
const valuesEditable = () => cur.mode === 'training' || cur.mode === 'single';
const setsHTML = () => {
  const st = cur.mode !== 'view', ed = valuesEditable();
  return cur.entry.sets.map((_, i) => setCard(cur.ex, cur.entry, i, ed, st)).join('')
    || '<p class="empty">Keine Sätze.</p>';
};
// Supersatz: Sätze nach Runden (Runde 1 = Satz 1 jeder Übung, …)
function roundsHTML() {
  const its = cur.order.map(id => cur.items[id]);
  const n = Math.max(0, ...its.map(c => c.entry.sets.length));
  const st = cur.mode !== 'view', ed = valuesEditable();
  let h = '';
  for (let r = 0; r < n; r++) {
    h +=`<section class="round" data-i="${r}"><h3>Runde ${r + 1}</h3>
      ${its.filter(c => r < c.entry.sets.length).map(c => `<a class="round-ex" href="#/tr/${cur.trId}/ex/${c.ex.id}">${esc(c.ex.name)} <span class="chev">›</span></a>
        ${setCard(c.ex, c.entry, r, ed, st)}`).join('')}
    </section>`;
  }
  return h || '<p class="empty">Keine Sätze.</p>';
}

function viewExercise(exId, trId) {
  const ex = exById(exId);
  if (!ex) return notFound();
  const d = draft();
  const t0 = trId ? trById(trId) : null, grp = t0 ? groupOf(t0, exId, sessionExIds(t0, d)) : null;
  let mode = 'view', entry;
  if (t0 && !grp && d && d.trainingId === trId) {
    mode = 'training';
    if (!d.ex[exId]) { d.ex[exId] = newEntry(ex, trId); saveDraft(d); }
    entry = d.ex[exId];
    if (!entry.trId) entry.trId = trId;
  } else if (!trId && single && single.exId === exId) {
    mode = 'single'; entry = single.entry;
  } else {
    entry = newEntry(ex, trId);
    // aus einem Training ohne laufendes Training: sieht aus wie im Training, Satzanzahl/Satzschema planbar, Werte gesperrt
    if (t0 && !grp) mode = 'plan';
  }
  cur = { ex, entry, mode, trId };
  const editable = mode !== 'view';
  // Übung eines Supersatzes: nur Übersicht, Sätze und Satzschema stehen auf der Supersatz-Seite
  const back = grp ? `#/tr/${trId}/g/${grp.id}` : trId ? `#/tr/${trId}` : '#/';
  const mx = maxUsed(ex, entry);
  // Diagramm: im Training nur das dieses Trainings, auf der einzelnen Übungsseite Auswahl (Start: „Alle“)
  if (t0) { ui.chartKey = location.hash; ui.chartTr = t0.name; }
  else if (ui.chartKey !== location.hash) { ui.chartKey = location.hash; ui.chartTr = ''; }
  // alle Trainings, in denen die Übung vorkommt oder Einträge hat
  const trNames = t0 ? [] : [...new Set([...state.trainings.filter(t => t.exercises.includes(exId)).map(t => t.name), ...exTrainings(exId)])];
  const chartNames = ex.type === 'weight' ? ['Gewichtsverlauf', 'Gesamtgewicht'] : ['Max. Wiederholungen', 'Summe Wiederholungen'];
  afterRender.push(drawCharts);
  // keine Bearbeiten-Seite: Name per Doppeltipp, Fotos in der Galerie, Löschen per Wischen auf der Startseite
  return `${header(ex.name, { back, rename: `ex:${exId}` })}
  <main class="exercise ${editable ? 'editing' : 'viewing'}">
    ${ex.photo ? `<div class="photo-lg tappable" data-photo="${esc(ex.photo)}" data-act="openTitle" data-ex="${exId}" aria-label="Galerie öffnen"></div>` : ''}
    ${mode === 'training' ? `<p class="pill">Training läuft</p>` : ''}
    ${mode === 'single' ? `<p class="pill">Einzeln erfassen</p>` : ''}
    ${editable ? entryHTML(ex, entry, trId, mx) : highlightsHTML(ex, trId)}
    ${mode === 'single' ? '<div class="actions"><button class="btn primary" data-act="saveSingle">Speichern</button><button class="btn" data-act="cancelSingle">Abbrechen</button></div>' : ''}
    <section class="charts">
      <div class="range-slider">
        <div class="filter-label">Zeitraum: <b id="rangeLbl">${rangeLabel()}</b></div>
        <input type="range" min="0" max="${RANGE_STEPS.length - 1}" step="1" value="${Math.max(0, RANGE_STEPS.indexOf(ui.range))}" data-bind="rangeSlide" aria-label="Zeitraum">
        <div class="range-ends"><span>Gesamt</span><span>1 Monat</span></div>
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
    ${mode === 'view' && !trId ? '<div class="actions"><button class="btn primary" data-act="startSingle">Einzeln erfassen</button></div>' : ''}
  </main>`;
}

// Eingabe (Training oder „Einzelne Übung erfassen“): Max, Satzschema, Sätze
function entryHTML(ex, entry, trId, mx) {
  return `${ex.type === 'weight' ? `<div class="max-row card-flat">
      <label class="field inline"><span>Max-Gewicht (kg)</span>
        <input inputmode="decimal" autocomplete="off" data-bind="max" value="${esc(entry.max ?? '')}" placeholder="${mx != null ? fmtNum(mx) : '–'}" ${cur.mode === 'plan' ? 'disabled' : ''}></label>
      <small class="muted max-note" id="maxnote">${maxNote(ex, entry)}</small>
    </div>` : ''}
    ${pyrOf(ex, entry) ? `<div id="pyr">${pyrHTML()}</div>`
      : `<div id="sets" data-setsort="sets">${setsHTML()}</div>
    <button class="btn add" data-act="addSet">+ Satz</button>`}
    ${trId && trById(trId) ? schemeSwitch(!!pyrOf(ex, entry), 'scheme') : ''}`;
}
// ---------- Einheit korrigieren: Graph antippen → Fenster mit › antippen → Sätze dieses Tages
const histKey = s => `${s.date} ${s.time}`;
// Bearbeitungsfenster: Werte als Text (wie eingetippt), Drops mit den Wiederholungen ihres Satzes
function openHistEdit(exId, key) {
  const s = sessions(exId).find(x => histKey(x) === key); if (!s) return;
  ui.hist = { exId, key, date: s.date, time: s.time, tr: s.tr, oldMax: s.max,
    oldBest: s.sets.length ? Math.max(...s.sets.map(r => r.weight ?? 0)) : null,
    sets: s.sets.map(r => ({ w: r.weight != null ? fmtNum(r.weight) : '', r: r.reps != null ? String(r.reps) : '',
      drops: s.drops.filter(d => d.set === r.set).map(d => (d.weight != null ? fmtNum(d.weight) : '')) })) };
}
function viewHist() {
  const h = ui.hist, ex = exById(h.exId); if (!ex) return '';
  const wt = ex.type === 'weight';
  const inp = (bind, v, i, k, mode, label) => `<input class="dw" inputmode="${mode}" autocomplete="off" data-bind="${bind}" data-i="${i}"${k != null ? ` data-k="${k}"` : ''} value="${esc(v)}" aria-label="${label}">`;
  const rows = h.sets.map((s, i) => swipeWrap(`<div class="drop-row hist-set"><span class="drop-lbl">Satz ${i + 1}</span>
      ${wt ? `${inp('histW', s.w, i, null, 'decimal', `Gewicht Satz ${i + 1}`)}<span class="muted drop-unit">kg</span>` : ''}
      ${inp('histR', s.r, i, null, 'numeric', `Wiederholungen Satz ${i + 1}`)}<span class="muted drop-unit">Wdh.</span></div>`, 'hset', `data-i="${i}"`)
    + s.drops.map((w, k) => swipeWrap(`<div class="drop-row hist-drop"><span class="drop-lbl">↳ Drop ${k + 1}</span>
      ${inp('histD', w, i, k, 'decimal', `Gewicht Drop ${k + 1}`)}<span class="muted drop-unit">kg</span></div>`, 'hdrop', `data-i="${i}" data-k="${k}"`)).join('')).join('');
  return `<div class="backdrop" data-act="histClose"></div>
  <div class="sheet" role="dialog" aria-label="Eintrag bearbeiten">
    <div class="sheet-head"><h3>${fmtDate(toTs(h.date, h.time))}${h.time ? ` · ${h.time}` : ''}</h3><button class="icon-btn" data-act="histClose" aria-label="Schließen">✕</button></div>
    <div class="hist-sets">${rows || '<p class="empty">Keine Sätze</p>'}</div>
    <button class="btn primary" data-act="histSave">Speichern</button>
    <button class="btn" data-act="histClose">Abbrechen</button>
  </div>`;
}
// Max dieser Einheit nach einer Korrektur: automatisch gesetztes Max neu berechnen, von Hand eingetragenes behalten
function histMax(ex, h, rows) {
  if (ex.type !== 'weight') return null;
  const main = rows.filter(r => !r.drop), best = main.length ? Math.max(...main.map(r => r.weight ?? 0)) : null;
  const before = sessions(ex.id).filter(s => s.t < toTs(h.date, h.time) && s.max != null).pop()?.max ?? null;
  const auto = best != null && (before == null || best > before) ? best : null;
  if (h.oldMax == null || h.oldMax === h.oldBest) return main.length ? auto : null;
  return main.length ? Math.max(h.oldMax, best ?? 0) : null;
}
function saveHist() {
  const h = ui.hist, ex = exById(h.exId); if (!ex) return;
  const rows = [], errs = [];
  h.sets.forEach((s, i) => {
    const w = ex.type === 'weight' ? parseNum(s.w) : null, r = parseNum(s.r);
    if (ex.type === 'weight' && w == null) errs.push(`Satz ${i + 1}: Gewicht fehlt`);
    rows.push({ date: h.date, time: h.time, set: i + 1, weight: w, reps: r, tr: h.tr, drop: 0 });
    s.drops.forEach((dw, k) => {
      const v = parseNum(dw);
      if (v == null) errs.push(`Satz ${i + 1}, Drop ${k + 1}: Gewicht fehlt`);
      rows.push({ date: h.date, time: h.time, set: i + 1, drop: k + 1, weight: v, reps: r, tr: h.tr });
    });
  });
  if (errs.length) return alert(errs.join('\n'));
  if (!rows.length && !confirm(`Eintrag vom ${fmtDate(toTs(h.date, h.time))}${h.time ? `, ${h.time}` : ''} ganz löschen?`)) return;
  pushOp({ t: 'session', id: ex.id, date: h.date, time: h.time, tr: h.tr, rows, max: histMax(ex, h, rows) });
  ui.hist = null; toast(rows.length ? 'Gespeichert' : 'Eintrag gelöscht'); render();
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
  (s.drops || []).forEach((_, k) => {
    const row = $(`.drop-row[data-k="${k}"]`, card); if (!row) return;
    const di = dropInfo(c.ex, c.entry, i, k);
    $('input.dw', row).placeholder = di.ph?.weight != null ? fmtNum(di.ph.weight) : '';
    const rp = $('.drop-reps', row); if (rp) rp.textContent = `× ${di.reps} Wdh.`;
  });
}
// ab Satz i alles aktualisieren (Pyramiden- und Drop-Vorschläge hängen vom Satz davor ab)
const updateSetsFrom = (c, i) => { for (let j = i; j < c.entry.sets.length; j++) updateSetUI(c, j); refreshPyrChart(); };
function persistEntry() {
  if (cur?.mode === 'plan') { // Planung: Satzanzahl und Dropsätze je Übung in diesem Training merken
    const t = trById(cur.trId); if (!t) return;
    t.sets ||= {};
    let changed = false;
    for (const c of curItems()) {
      if (t.sets[c.ex.id] !== c.entry.sets.length) { t.sets[c.ex.id] = c.entry.sets.length; changed = true; }
      if (rememberDrops(t, c.ex, c.entry)) changed = true;
    }
    if (changed) saveTrainings();
    return;
  }
  if (cur?.mode !== 'training') return;
  const d = draft(); if (!d) return;
  for (const c of curItems()) d.ex[c.ex.id] = c.entry;
  saveDraft(d);
}
function rerenderSets() {
  const p = $('#pyr'); if (p) { p.innerHTML = pyrHTML(); return; }
  if (cur.items) { $('#rounds').innerHTML = roundsHTML(); return; }
  $('#sets').innerHTML = setsHTML();
}

// =====================================================================
// Diagramme
// =====================================================================
// Schieberegler für den Zeitraum (wie im Tourenbuch): links „Gesamt“, rechts der letzte Monat (Werte in Monaten)
const RANGE_STEPS = ['all', 60, 48, 36, 24, 18, 12, 9, 6, 3, 2, 1];
function rangeLabel(r = ui.range) {
  if (r === 'all' || !RANGE_STEPS.includes(r)) return 'Gesamt';
  if (r === 1) return 'letzter Monat';
  if (r < 12) return `letzte ${r} Monate`;
  if (r === 12) return 'letztes Jahr';
  return `letzte ${String(r / 12).replace('.', ',')} Jahre`;
}
function rangeFrom(ex, allPts) {
  const now = Date.now();
  const months = typeof ui.range === 'number' ? ui.range : null;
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
    // Zweites Tippen auf das Fenster öffnet die Einheit dieses Tages zum Korrigieren (›)
    const sess = sessions(cur.ex.id).find(s => s.t === best && (s.sets.length || s.drops.length));
    tip.dataset.act = sess ? 'openHist' : ''; tip.dataset.k = sess ? histKey(sess) : '';
    tip.classList.toggle('tappable', !!sess);
    tip.innerHTML = `<div class="tip-date">${fmtDate(best)} · ${hhmm(new Date(best))}${sess ? '<span class="chev">›</span>' : ''}</div>` +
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
  if (e.target.closest?.('.plot .hit, .plot .tip')) return;
  $$('.plot .tip').forEach(t => { t.hidden = true; });
  $$('.plot .cross').forEach(c => c.setAttribute('visibility', 'hidden'));
});

// =====================================================================
// Aktionen
// =====================================================================
const ACTIONS = {
  export: () => exportExcel(),
  closeExport() { ui.exportPrompt = false; render(); },
  openSync() { ui.sync = true; render(); },
  closeSync() { ui.sync = false; render(); },
  syncExport() { ui.sync = false; render(); exportExcel(); },
  openHelp() { ui.help = true; render(); },
  closeHelp() { ui.help = false; render(); },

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
    let rowOps = 0;
    for (const [exId, entry] of Object.entries(d.ex)) {
      const ex = exById(exId); if (!ex) continue;
      if ((d.removed || []).includes(exId)) continue;
      const { rows, errors, newMax } = entryRows(ex, entry, date, time, trName, true); // geöffnet = graue Werte zählen
      errs.push(...errors);
      if (rows.length) { ops.push({ t: 'rows', id: exId, rows }); rowOps++; }
      if (newMax != null) maxes.push(`${ex.name} ${fmtNum(newMax)} kg`);
    }
    if (errs.length) { alert('Bitte prüfen:\n\n' + errs.join('\n')); return; }
    // Aufbau der Einheit mit dem Training vergleichen (vor dem Speichern, „letztes Mal“ ist noch das vorige Training)
    const adopt = t ? structDiff(t, d) : null;
    const strava = rowOps ? stravaText(t, d, trName, now) : '';
    if (adopt) pinPlan(t, adopt);
    localStorage.removeItem(LS.draft);
    if (ops.length) commitOps(ops);
    toast(maxes.length ? `Neues Max: ${maxes.join(', ')}` : rowOps ? 'Training gespeichert' : 'Training beendet');
    ui.adopt = adopt;
    ui.strava = strava;
    ui.exportPrompt = !adopt && !!localStorage.getItem(LS.dirty);
    go('#/');
  },
  // Nach dem Beenden: geänderten Aufbau ins Training übernehmen oder nur für dieses Mal
  adoptYes() {
    const a = ui.adopt, t = a && trById(a.trId);
    if (t) {
      t.exercises = a.ids.slice();
      for (const [id, n] of Object.entries(a.sets)) t.sets[id] = n;
      t.drops ||= {};
      for (const [id, cnt] of Object.entries(a.drops)) t.drops[id] = cnt;
      t.groups = a.groups.map(g => ({ ...g, ex: g.ex.filter(x => a.ids.includes(x)) })).filter(g => g.ex.length > 1);
      t.pyr = Object.fromEntries(Object.entries(a.pyr).filter(([id]) => a.ids.includes(id)));
      saveTrainings();
      toast(`„${t.name}“ angepasst`);
    }
    ui.adopt = null; ui.exportPrompt = !!localStorage.getItem(LS.dirty); render();
  },
  adoptNo() { ui.adopt = null; ui.exportPrompt = !!localStorage.getItem(LS.dirty); render(); },
  // Strava-Text: Kopieren (iOS braucht den Tipp als Auslöser), sonst Text markieren
  async stravaCopy() {
    try { await navigator.clipboard.writeText(ui.strava); toast('Kopiert'); }
    catch { const ta = $('.strava-text'); if (ta) { ta.focus(); ta.select(); ta.setSelectionRange(0, ta.value.length); } toast('Markiert'); }
  },
  stravaDone() { ui.strava = ''; render(); },
  // Verlauf auf der Übungsseite
  openHist(el) { openHistEdit(cur?.ex?.id, el.dataset.k); render(); },
  histClose() { ui.hist = null; render(); },
  histSave() { saveHist(); },
  // Übung hinzufügen (unten) bzw. an einer Stelle einfügen – mit und ohne laufendes Training
  openPicker(el) { ui.picker = { trId: route().parts[1], pos: +el.dataset.pos }; ui.pickSearch = ''; render(); },
  closePicker() { ui.picker = false; render(); },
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
  // Supersatz: Runde = je Übung ein Satz
  addRound() { curItems().forEach(addSetTo); persistEntry(); rerenderSets(); refreshMaxUI(); },
  // Dropsätze
  addDrop(el) {
    const c = cx(el), s = c.entry.sets[+el.dataset.i];
    (s.drops ||= []).push(newDrop()); persistEntry(); rerenderSets();
  },
  // Drop-Gewicht ±2,5 kg (ab dem Vorschlag bzw. dem eingestellten Wert)
  dropW(el) {
    const c = cx(el), i = +el.dataset.i, k = +el.dataset.k;
    const d = c.entry.sets[i].drops[k], cur0 = dropInfo(c.ex, c.entry, i, k).weight ?? 0;
    d.w = fmtNum(Math.max(0, Math.round((cur0 + +el.dataset.d * 2.5) * 100) / 100));
    const dw = $(`${setSel(c, i)} .drop-row[data-k="${k}"] input.dw`); if (dw) dw.value = d.w;
    persistEntry(); updateSetUI(c, i);
  },
  // Satzschema der Übung im Training: normal oder Pyramide
  scheme(el) {
    const t = trById(cur.trId); if (!t) return;
    editStruct(t, s => { if (el.dataset.v === 'p') s.pyr[cur.ex.id] ||= {}; else delete s.pyr[cur.ex.id]; });
    render();
  },
  // Supersatz: ein Schalter für alle Übungen der Gruppe
  grpScheme(el) {
    const t = trById(cur.trId); if (!t) return;
    editStruct(t, s => { for (const c of curItems()) { if (el.dataset.v === 'p') s.pyr[c.ex.id] ||= {}; else delete s.pyr[c.ex.id]; } });
    render();
  },
  // Pyramide: Spitze ±1 Wdh. = ±2 Sätze bzw. Runden (bei allen Übungen); Drops bleiben am letzten Satz
  pyrSets(el) {
    const its = curItems(), n = its[0]?.entry.sets.length || 1;
    const peak = Math.max(1, pyrPeak(n) + +el.dataset.d);
    for (const c of its) pyrResize(c, 2 * peak - 1);
    persistEntry(); rerenderSets(); refreshMaxUI();
  },
  // Supersatz-Gruppen
  openGroup() { ui.grpPick = { key: location.hash, trId: route().parts[1], sel: [] }; render(); },
  closeGroup() { ui.grpPick = null; render(); },
  makeGroup() {
    const g = ui.grpPick; const t = g && trById(g.trId); if (!t) return;
    const ids = sessionExIds(t, draft());
    const sel = ids.filter(id => g.sel.includes(id));
    if (sel.length < 2) return alert('Bitte mindestens zwei Übungen auswählen.');
    editStruct(t, s => s.groups.push({ id: uid(), ex: sel }));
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
    $$('button', el.closest('.seg-switch')).forEach(b => b.classList.toggle('on', b === el)); drawCharts();
  },
  chartTr(el) { ui.chartTr = el.dataset.n; $$('.tr-filter .chip').forEach(c => c.classList.toggle('on', c === el)); drawCharts(); },
  rep(el) {
    const c = cx(el), i = +el.dataset.i, s = c.entry.sets[i], inf = setInfo(c.ex, c.entry, i);
    s.r = clampReps(c.ex, inf.reps + +el.dataset.d);
    const ri = $(`${setSel(c, i)} input[data-bind=r]`); if (ri) ri.value = s.r;
    s.ok = false; persistEntry(); updateSetsFrom(c, i); refreshMaxUI();
  },

  // Einzelne Übung
  startSingle() { single = { exId: cur.ex.id, entry: newEntry(cur.ex) }; render(); window.scrollTo(0, 0); },
  cancelSingle() { single = null; render(); },
  saveSingle() {
    const now = new Date();
    const { rows, errors, newMax } = entryRows(cur.ex, single.entry, iso(now), hhmm(now), SINGLE, true);
    if (errors.length) { alert('Bitte prüfen:\n\n' + errors.join('\n')); return; }
    const so = setCountOp(cur.ex, single.entry);
    single = null;
    const ops = [...(rows.length ? [{ t: 'rows', id: cur.ex.id, rows }] : []), ...(so ? [so] : [])];
    if (ops.length) commitOps(ops);
    toast(newMax != null ? `Gespeichert · Neues Max: ${fmtNum(newMax)} kg` : rows.length ? 'Gespeichert' : 'Keine Werte geändert – nichts eingetragen');
    render();
  },

  // Neue Übung: Typ abfragen, dann mit Platzhalternamen anlegen (Name gleich zum Umbenennen offen)
  newEx() { ui.newEx = ui.picker ? { trId: ui.picker.trId, pos: ui.picker.pos } : {}; ui.picker = false; render(); },
  closeNewEx() { ui.newEx = null; render(); },
  createEx(el) {
    const ctx = ui.newEx || {}; ui.newEx = null;
    let name = 'Neue Übung', n = 2;
    while (state.model.exercises.some(e => e.name.trim().toLowerCase() === name.toLowerCase())) name = `Neue Übung ${n++}`;
    const id = uid();
    pushOp({ t: 'addEx', ex: { id, name, type: el.dataset.type === 'bw' ? 'bw' : 'weight', photo: '', created: iso(new Date()), rmin: 0, rmax: 20 } });
    const t = ctx.trId && trById(ctx.trId);
    if (t) { // aus „Übung hinzufügen“ eines Trainings: gleich an der gewählten Stelle einfügen
      const d = draft(), running = d && d.trainingId === t.id;
      const ids = sessionExIds(t, d);
      if (running) { d.added.push(id); saveDraft(d); } else t.exercises.push(id);
      ids.splice(Math.min(ctx.pos ?? ids.length, ids.length), 0, id);
      saveOrder(t.id, ids);
    }
    ui.rename = `ex:${id}`;
    go(t ? `#/tr/${t.id}/ex/${id}` : `#/ex/${id}`);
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
      editStruct(t, s => { s.groups = s.groups.filter(g => `g:${g.id}` !== id); });
      toast('Supersatz getrennt'); render();
    }
    else if (kind === 'hset') { ui.hist.sets.splice(+w.dataset.i, 1); render(); }
    else if (kind === 'hdrop') { ui.hist.sets[+w.dataset.i].drops.splice(+w.dataset.k, 1); render(); }
    else if (kind === 'drop') {
      const c = cx(w), s = c.entry.sets[+w.dataset.i];
      s.drops.splice(+w.dataset.k, 1); if (!s.drops.length) delete s.drops;
      persistEntry(); rerenderSets();
    }
    else if (kind === 'set') {
      const c = cx(w);
      if (c.entry.sets.length <= 1 && cur.items) { leaveGroup(c.ex); return; } // Supersatz: Übung aus dem Supersatz nehmen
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
  if (!confirm(`„${ex.name}“ wirklich löschen?\n\nDas Excel-Blatt mit allen Einträgen sowie alle Fotos und Videos werden ebenfalls gelöscht. Das kann nicht rückgängig gemacht werden.`)) return false;
  discardGallery(ex.id);
  if (ex.photo) forgetMedia(ex.photo);
  pushOp({ t: 'delEx', id: ex.id });
  let changed = false;
  for (const t of state.trainings) {
    if (t.exercises.includes(ex.id)) { t.exercises = t.exercises.filter(x => x !== ex.id); changed = true; }
    if (t.sets?.[ex.id]) { delete t.sets[ex.id]; changed = true; }
    if (t.pyr?.[ex.id]) { delete t.pyr[ex.id]; changed = true; }
    if (t.drops?.[ex.id]) { delete t.drops[ex.id]; changed = true; }
    if (dropFromGroups(t, ex.id)) changed = true;
  }
  if (changed) saveTrainings();
  const d = draft();
  if (d) {
    d.added = d.added.filter(x => x !== ex.id); delete d.ex[ex.id];
    if (d.groups) dropFromGroups(d, ex.id);
    if (d.pyr) delete d.pyr[ex.id];
    saveDraft(d);
  }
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
// Supersatz-Seite: letzter Satz einer Übung gelöscht → Übung aus dem Supersatz nehmen (sie bleibt einzeln im Training).
// Im laufenden Training nur für diese Einheit; ihre Eingabe wird verworfen (kein ✓, wird nicht gespeichert).
function leaveGroup(ex) {
  const t = trById(cur.trId), gid = route().parts[3]; if (!t) return;
  editStruct(t, s => { s.groups = s.groups.map(g => g.id === gid ? { ...g, ex: g.ex.filter(x => x !== ex.id) } : g).filter(g => g.ex.length > 1); });
  const d = draft();
  if (d && d.trainingId === t.id) { delete d.ex[ex.id]; saveDraft(d); }
  toast(`„${ex.name}“ aus dem Supersatz genommen`);
  const g = trGroups(t).find(x => x.id === gid);
  if (g && groupOf(t, g.ex[0], sessionExIds(t, draft()))) render(); else go(`#/tr/${t.id}`);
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
  homeSearch(el) { ui.homeSearch = el.value; $('#exlist').innerHTML = homeExList(); loadPhotos($('#exlist')); tlList = null; updateTimeline(); },
  pickSearch(el) { ui.pickSearch = el.value; $('#picklist').innerHTML = pickList(pickCandidates()); loadPhotos($('#picklist')); tlList = null; updateTimeline(); },
  desc(el) { autoGrow(el); },
  // Zeitraum: nur Beschriftung und Diagramm neu, damit der Regler beim Ziehen nicht ersetzt wird
  rangeSlide(el) { ui.range = RANGE_STEPS[+el.value] ?? 'all'; const l = $('#rangeLbl'); if (l) l.textContent = rangeLabel(); drawCharts(); },
  histW(el) { ui.hist.sets[+el.dataset.i].w = el.value; },
  histR(el) { ui.hist.sets[+el.dataset.i].r = el.value; },
  histD(el) { ui.hist.sets[+el.dataset.i].drops[+el.dataset.k] = el.value; },
  importFile(el) { const f = el.files && el.files[0]; el.value = ''; if (ui.sync) { ui.sync = false; render(); } if (f) importExcel(f); },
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
  ui.picker = false; ui.descEdit = null; ui.sync = false; ui.help = false; ui.hist = null;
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
  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    // Updates sofort: beim Zurückkehren in die App nach einer neuen Version suchen, neue Version lädt die Seite einmal neu
    const hadSW = !!navigator.serviceWorker.controller;
    navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).catch(() => {});
    let reloaded = false;
    navigator.serviceWorker.addEventListener('controllerchange', () => { if (hadSW && !reloaded) { reloaded = true; location.reload(); } });
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') navigator.serviceWorker.getRegistration().then(r => r && r.update()).catch(() => {}); });
  }
}
init();
