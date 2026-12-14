/**
 * Timeliste-app – backend (Google Apps Script)
 * Legges inn via Utvidelser → Apps Script i regnearket «Timeliste 2026».
 * Implementeres som nettapp: Kjør som «Meg», tilgang «Alle». Appen må ha API-nøkkelen (se oppsett()).
 *
 * Arkoppsett:
 *  Rad 1: B1 «Uke: N», dato øverst i hver dagblokk
 *  Rad 2: dagnavn, rad 4: timetyper (Teknikker, Montør, Intern, 50% – helg: Teknikker, Montør, 50%, 100%)
 *  Rad 5–27: jobber (A = Ordre nr, B = Jobb)
 *  Per dag 9 kolonner: 4 timekolonner, Servicebil, Km, Bom, Parkering, Kommentar
 *  Man C · Tir L · Ons U · Tor AD · Fre AM · Lør AV · Søn BE
 */

const CFG = {
  TEMPLATE: 'Mal',
  FIRST_ROW: 5,
  LAST_ROW: 27,
  SUM_ROW: 28,
  DAYSUM_ROW: 29,
  BLOCK: 9,
  DAY_COLS: [3, 12, 21, 30, 39, 48, 57],    // C, L, U, AD, AM, AV, BE
  DAY_NAMES: ['Mandag', 'Tirsdag', 'Onsdag', 'Torsdag', 'Fredag', 'Lørdag', 'Søndag'],
  WEEKEND_HOURS: ['Teknikker', 'Montør', 0.5, 1],   // 0.5/1 vises som 50%/100%
  EXTRA: ['servicebil', 'km', 'bom', 'parkering', 'kommentar'],
  FILE_NAME: 'Timeliste ',
  RECENT_WEEKS: 8
};
const LAST_COL = CFG.DAY_COLS[6] + CFG.BLOCK - 1;    // BM = 65
const KV_COL = LAST_COL + 1;                           // BN = 66: «Kvittert» (dato) per jobbrad

/* ---------- Web-app og meny ---------- */

function doGet() {
  return ContentService.createTextOutput('Timeliste-API kjører. Bruk appen.');
}

/**
 * API for appen (PWA). Body: {"key":"…","fn":"getWeek","args":[…]}
 * Appen sender som text/plain for å unngå CORS-preflight.
 */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const key = props_().getProperty('API_KEY');
    if (!key || req.key !== key) throw new Error('Feil API-nøkkel.');
    const fns = {
      ping: () => ({ name: SpreadsheetApp.getActive().getName() }),
      getWeek: getWeek_,
      saveEntry: saveEntry_,
      deleteJobRow: deleteJobRow_,
      setKvittert: setKvittert_
    };
    if (!fns[req.fn]) throw new Error('Ukjent funksjon: ' + req.fn);
    out = { ok: true, data: fns[req.fn].apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Timeliste')
    .addItem('Legg til lørdag/søndag i denne fanen', 'leggTilHelgDenneFanen')
    .addToUi();
}

function leggTilHelgDenneFanen() {
  const sh = SpreadsheetApp.getActiveSheet();
  const ok = addWeekend_(sh);
  SpreadsheetApp.getActive().toast(ok ? 'Lørdag og søndag er lagt til i «' + sh.getName() + '».' : 'Fanen har allerede helg.');
}

/* ---------- Dato / uke ---------- */

function parseDate_(s) {
  const p = s.split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2], 12);
}
function fmt_(d) {
  return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
}
function isoWeek_(d) {
  const t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  const day = t.getUTCDay() || 7;
  t.setUTCDate(t.getUTCDate() + 4 - day);
  const yStart = new Date(Date.UTC(t.getUTCFullYear(), 0, 1));
  return { week: Math.ceil(((t - yStart) / 86400000 + 1) / 7), year: t.getUTCFullYear() };
}
function mondayOf_(d) {
  const m = new Date(d.getFullYear(), d.getMonth(), d.getDate(), 12);
  m.setDate(m.getDate() - ((m.getDay() + 6) % 7));
  return m;
}
function colA1_(c) {
  let s = '';
  while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); }
  return s;
}

/* ---------- Helg ---------- */

function hasWeekend_(sh) {
  return sh.getMaxColumns() >= LAST_COL && String(sh.getRange(2, CFG.DAY_COLS[5]).getValue()).trim() === 'Lørdag';
}

/** Legger til lørdag og søndag som kopi av fredagsblokka. Gjør ingenting hvis de finnes. */
function addWeekend_(sh) {
  if (hasWeekend_(sh)) return false;
  if (sh.getMaxColumns() < LAST_COL) sh.insertColumnsAfter(sh.getMaxColumns(), LAST_COL - sh.getMaxColumns());
  const fri = CFG.DAY_COLS[4], B = CFG.BLOCK, rows = CFG.DAYSUM_ROW;
  const src = sh.getRange(1, fri, rows, B);
  [5, 6].forEach(d => {
    const c = CFG.DAY_COLS[d];
    const dst = sh.getRange(1, c, rows, B);
    dst.breakApart();
    src.copyTo(dst);                                   // format, sammenslåinger og sum-formler (forskyves automatisk)
    sh.getRange(1, c).setFormula('=' + colA1_(c - B) + '1+1');   // dato = dagen før + 1
    sh.getRange(2, c).setValue(CFG.DAY_NAMES[d]);
    sh.getRange(4, c, 1, 4).setValues([CFG.WEEKEND_HOURS]);
    sh.getRange(4, c + 2, 1, 2).setNumberFormat('0%');
    sh.getRange(CFG.FIRST_ROW, c, CFG.LAST_ROW - CFG.FIRST_ROW + 1, B).clearContent();
    for (let i = 0; i < B; i++) sh.setColumnWidth(c + i, sh.getColumnWidth(fri + i));
  });
  sh.getRange(CFG.DAYSUM_ROW, 2).setFormula('=SUM(C' + CFG.DAYSUM_ROW + ':' + colA1_(LAST_COL) + CFG.DAYSUM_ROW + ')');
  return true;
}

/* ---------- Regneark per år ---------- */

function props_() { return PropertiesService.getScriptProperties(); }

function getYearFile_(year, create) {
  const p = props_();
  const id = p.getProperty('FILE_' + year);
  if (id) return SpreadsheetApp.openById(id);

  const active = SpreadsheetApp.getActive();
  if (active) {
    const m = active.getName().match(/(20\d\d)/);
    if (m && !p.getProperty('FILE_' + m[1])) p.setProperty('FILE_' + m[1], active.getId());
    if (m && Number(m[1]) === year) return active;
  }
  if (!create) return null;

  // Nytt år: kopier fjorårets dokument, fjern alle «Uke»-faner, behold «Mal» og resten
  const prevId = p.getProperty('FILE_' + (year - 1)) || (active && active.getId());
  if (!prevId) throw new Error('Fant ikke et tidligere regneark å kopiere fra.');
  const prevFile = DriveApp.getFileById(prevId);
  const parents = prevFile.getParents();
  const folder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const copy = prevFile.makeCopy(CFG.FILE_NAME + year, folder);
  const ss = SpreadsheetApp.openById(copy.getId());
  ss.getSheets().forEach(sh => { if (/^Uke \d+$/.test(sh.getName())) ss.deleteSheet(sh); });
  p.setProperty('FILE_' + year, ss.getId());
  return ss;
}

function getWeekSheet_(dateStr, create) {
  const d = parseDate_(dateStr);
  const iw = isoWeek_(d);
  const ss = getYearFile_(iw.year, create);
  if (!ss) return { ss: null, sheet: null, iw };
  const name = 'Uke ' + iw.week;
  let sh = ss.getSheetByName(name);
  if (!sh && create) sh = createWeekSheet_(ss, name, iw, mondayOf_(d));
  return { ss, sheet: sh, iw };
}

function createWeekSheet_(ss, name, iw, monday) {
  const tpl = ss.getSheetByName(CFG.TEMPLATE);
  if (!tpl) throw new Error('Fant ikke fanen «' + CFG.TEMPLATE + '».');
  addWeekend_(tpl);
  const sh = tpl.copyTo(ss).setName(name);

  let pos = ss.getSheets().indexOf(tpl) + 1;
  ss.getSheets().forEach((s, i) => {
    const m = s.getName().match(/^Uke (\d+)$/);
    if (m && Number(m[1]) < iw.week) pos = Math.max(pos, i + 1);
  });
  ss.setActiveSheet(sh);
  ss.moveActiveSheet(pos + 1);

  sh.getRange(CFG.FIRST_ROW, 1, CFG.LAST_ROW - CFG.FIRST_ROW + 1, LAST_COL).clearContent();
  sh.getRange('A1').setValue(' ');
  sh.getRange('B1').setValue('Uke: ' + iw.week);
  setWeekDates_(sh, monday);
  return sh;
}

/** Skriver datoene som verdier (ikke formel – unngår komma/semikolon-problem i norsk språkoppsett). */
function setWeekDates_(sh, monday) {
  for (let i = 0; i < 5; i++) {        // lør/søn følger fredag via formel (=AM1+1)
    const dd = new Date(monday); dd.setDate(monday.getDate() + i);
    sh.getRange(1, CFG.DAY_COLS[i]).setValue(new Date(dd.getFullYear(), dd.getMonth(), dd.getDate()));
  }
}

/** Kjør én gang: retter datoene i alle ukefaner som viser feil i rad 1. */
function fiksDatoer() {
  const ss = SpreadsheetApp.getActive();
  const year = Number((ss.getName().match(/(20\d\d)/) || [])[1]);
  let n = 0;
  ss.getSheets().forEach(sh => {
    const m = sh.getName().match(/^Uke (\d+)$/);
    if (!m) return;
    const shown = sh.getRange(1, CFG.DAY_COLS[0]).getDisplayValue();
    if (!/^#/.test(shown)) return;
    // Mandag i ISO-uke m[1] av året
    const jan4 = new Date(year, 0, 4, 12);
    const mon = mondayOf_(jan4);
    mon.setDate(mon.getDate() + (Number(m[1]) - 1) * 7);
    setWeekDates_(sh, mon);
    n++;
  });
  Logger.log('Rettet datoer i ' + n + ' fane(r).');
}

/* ---------- Lesing ---------- */

function readJobs_(sh, ndays) {
  const n = CFG.LAST_ROW - CFG.FIRST_ROW + 1;
  const width = Math.min(KV_COL, sh.getMaxColumns());
  const vals = sh.getRange(CFG.FIRST_ROW, 1, n, width).getValues();
  const jobs = [];
  vals.forEach((r, i) => {
    const cell = k => (k < r.length && r[k] !== '' ? r[k] : '');
    const days = CFG.DAY_COLS.slice(0, ndays).map(c => {
      const o = { h: [0, 1, 2, 3].map(k => cell(c - 1 + k)) };
      CFG.EXTRA.forEach((f, k) => { o[f] = cell(c - 1 + 4 + k); });
      return o;
    });
    const hasData = r[0] !== '' || r[1] !== '' || days.some(d => d.h.some(x => x !== '') || CFG.EXTRA.some(f => d[f] !== ''));
    const kv = r.length >= KV_COL && r[KV_COL - 1] !== '' ? (r[KV_COL - 1] instanceof Date ? fmt_(r[KV_COL - 1]) : String(r[KV_COL - 1])) : '';
    if (hasData) jobs.push({ row: CFG.FIRST_ROW + i, ordre: r[0] === '' ? '' : String(r[0]), jobb: String(r[1]), days, kvittert: kv });
  });
  return jobs;
}

function readLabels_(sh, ndays) {
  const lbl = CFG.DAY_COLS.map((c, d) => d < 5 ? ['Teknikker', 'Montør', 'Intern', '50%'] : ['Teknikker', 'Montør', '50%', '100%']);
  if (!sh) return lbl;
  const row = sh.getRange(4, 1, 1, Math.min(LAST_COL, sh.getMaxColumns())).getDisplayValues()[0];
  CFG.DAY_COLS.slice(0, ndays).forEach((c, d) => {
    const l = row.slice(c - 1, c + 3).map(String);
    if (l.every(x => x.trim())) lbl[d] = l;
  });
  return lbl;
}

/** Hent en uke. dateStr = hvilken som helst dato i uka (YYYY-MM-DD). */
function getWeek_(dateStr) {
  const monday = mondayOf_(parseDate_(dateStr));
  const ws = getWeekSheet_(dateStr, false);
  const ndays = ws.sheet && !hasWeekend_(ws.sheet) ? 5 : 7;
  const dates = CFG.DAY_COLS.map((_, i) => { const x = new Date(monday); x.setDate(monday.getDate() + i); return fmt_(x); });
  const jobs = ws.sheet ? readJobs_(ws.sheet, ndays) : [];
  // Fyll inn tomme helgedager for eldre uker uten helgkolonner
  const empty = () => ({ h: ['', '', '', ''], servicebil: '', km: '', bom: '', parkering: '', kommentar: '' });
  jobs.forEach(j => { while (j.days.length < 7) j.days.push(empty()); });
  return {
    week: ws.iw.week,
    year: ws.iw.year,
    dates,
    exists: !!ws.sheet,
    labels: readLabels_(ws.sheet, ndays),
    jobs,
    url: ws.ss ? ws.ss.getUrl() + (ws.sheet ? '#gid=' + ws.sheet.getSheetId() : '') : null,
    suggestions: getSuggestions_(ws.ss, ws.iw.week)
  };
}

function getSuggestions_(ss, week) {
  if (!ss) return [];
  const seen = {}, out = [];
  for (let w = week; w > week - CFG.RECENT_WEEKS && w > 0; w--) {
    const sh = ss.getSheetByName('Uke ' + w);
    if (!sh) continue;
    sh.getRange(CFG.FIRST_ROW, 1, CFG.LAST_ROW - CFG.FIRST_ROW + 1, 2).getValues().forEach(r => {
      const jobb = String(r[1]).trim(); if (!jobb) return;
      const ordre = r[0] === '' ? '' : String(r[0]);
      const key = (ordre + '|' + jobb).toLowerCase();
      if (!seen[key]) { seen[key] = 1; out.push({ ordre, jobb }); }
    });
  }
  return out;
}

/* ---------- Skriving ---------- */

function num_(v) {
  if (v === '' || v === null || v === undefined) return '';
  const n = Number(String(v).replace(',', '.').replace(/\s/g, ''));
  return isNaN(n) || n === 0 ? '' : n;
}

/**
 * Lagre én jobb for én dag.
 * entry = { date, row?, ordre, jobb, values:{ h:[4 timeverdier], servicebil, km, bom, parkering, kommentar } }
 */
function saveEntry_(entry) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = parseDate_(entry.date);
    const dow = (d.getDay() + 6) % 7;
    const ws = getWeekSheet_(entry.date, true);
    const sh = ws.sheet;
    if (dow > 4) addWeekend_(sh);

    const jobb = String(entry.jobb || '').trim();
    const ordreNum = num_(entry.ordre);
    const ordre = ordreNum === '' ? String(entry.ordre || '').trim() : ordreNum;
    if (!jobb && ordre === '') throw new Error('Mangler jobbnavn eller ordrenummer.');

    let row = entry.row;
    const n = CFG.LAST_ROW - CFG.FIRST_ROW + 1;
    const all = sh.getRange(CFG.FIRST_ROW, 1, n, Math.min(LAST_COL, sh.getMaxColumns())).getValues();
    if (!row) {
      for (let i = 0; i < n; i++) {
        const o = String(all[i][0]).replace(/\s/g, ''), j = String(all[i][1]).trim().toLowerCase();
        if ((ordre !== '' && o === String(ordre).replace(/\s/g, '')) || (jobb && j === jobb.toLowerCase())) { row = CFG.FIRST_ROW + i; break; }
      }
    }
    if (!row) {
      const i = all.findIndex(r => r.every(c => c === ''));
      if (i < 0) throw new Error('Uka er full (rad 5–27 er brukt).');
      row = CFG.FIRST_ROW + i;
    }
    sh.getRange(row, 1, 1, 2).setValues([[ordre, jobb]]);

    const v = entry.values || {};
    const h = (v.h || []).concat(['', '', '', '']).slice(0, 4).map(num_);
    const out = h.concat([
      v.servicebil ? 1 : '',
      num_(v.km), num_(v.bom), num_(v.parkering),
      String(v.kommentar || '').trim()
    ]);
    sh.getRange(row, CFG.DAY_COLS[dow], 1, CFG.BLOCK).setValues([out]);
    if (sh.getMaxColumns() >= KV_COL) sh.getRange(row, KV_COL).clearContent();   // endret linje må kvitteres på nytt
    SpreadsheetApp.flush();
    return getWeek_(entry.date);
  } finally {
    lock.releaseLock();
  }
}

function deleteJobRow_(dateStr, row) {
  const ws = getWeekSheet_(dateStr, false);
  if (!ws.sheet) throw new Error('Uka finnes ikke.');
  if (row < CFG.FIRST_ROW || row > CFG.LAST_ROW) throw new Error('Ugyldig rad.');
  ws.sheet.getRange(row, 1, 1, Math.min(KV_COL, ws.sheet.getMaxColumns())).clearContent();
  return getWeek_(dateStr);
}

/** Kvitter (on=true) eller fjern kvittering for en jobbrad i uka. Lagrer datoen den ble kvittert. */
function setKvittert_(dateStr, row, on) {
  const ws = getWeekSheet_(dateStr, false);
  if (!ws.sheet) throw new Error('Uka finnes ikke.');
  if (row < CFG.FIRST_ROW || row > CFG.LAST_ROW) throw new Error('Ugyldig rad.');
  const sh = ws.sheet;
  if (sh.getMaxColumns() < KV_COL) sh.insertColumnsAfter(sh.getMaxColumns(), KV_COL - sh.getMaxColumns());
  const head = sh.getRange(4, KV_COL);
  if (head.getValue() === '') head.setValue('Kvittert').setFontWeight('bold');
  const c = sh.getRange(row, KV_COL);
  if (on) { const t = new Date(); c.setValue(new Date(t.getFullYear(), t.getMonth(), t.getDate())).setNumberFormat('d.m'); }
  else c.clearContent();
  SpreadsheetApp.flush();
  return getWeek_(dateStr);
}

/**
 * Kjør én gang fra editoren: godkjenner tilganger, registrerer 2026-arket
 * og legger lørdag/søndag inn i «Mal» (så alle nye uker får helg).
 */
function oppsett() {
  const ss = SpreadsheetApp.getActive();
  getYearFile_(isoWeek_(new Date()).year, false);
  const tpl = ss.getSheetByName(CFG.TEMPLATE);
  Logger.log(addWeekend_(tpl) ? 'Lørdag/søndag lagt til i Mal.' : 'Mal hadde allerede helg.');
  if (!props_().getProperty('API_KEY')) props_().setProperty('API_KEY', Utilities.getUuid().replace(/-/g, ''));
  Logger.log('API-nøkkel (lim inn i appen): ' + props_().getProperty('API_KEY'));
}
