"use strict";
const Desktop = window.__TAURI__ || null;     // set in the desktop app, see desktop.js
const $ = s => document.querySelector(s);
const PRESETS = ['0.9', '1.0', '1.1', '1.2', '1.35', '1.5', '1.8', '2.5', '3.3', '5.0'];
const UNSET = '#3a404c';
const JEDEC = 'ABCDEFGHJKLMNPRTUVWY';   // JEDEC row letters (no I O Q S X Z)

const S = {
  wb: null, source: null, file: null,           // source: see parseFile(); file: the file on disk (desktop app only)
  fileName: '', sheet: '', rows: [], headerRow: 0,  // headerRow: 1-based, 0 = none
  origin: { r: 0, c: 0 },                       // sheet cell of rows[0][0]
  map: { x: -1, y: -1, pin: -1, bank: -1, name: -1, alt: -1, net: -1, volt: -1 }, yDown: false,
  balls: [], banks: [], bankIdx: new Map(),
  // The file is the only state: nothing is stored in the browser. Edits live in nets/volts until Export.
  nets: {}, volts: {}, fileVolts: {},           // nets: sheet row -> net; volts: bank -> voltage; fileVolts: from the file
  cx: 0, cy: 0, pitch: 1, r: 0.4, bbox: null, gridLabels: [], pin1: null,
  fromNames: false,          // the user agreed to draw this sheet from its ball names if it has no X/Y
  byName: false,             // and it is drawn that way now
  srcSide: 'top', dispSide: 'top', rot: 0, scale: 1, panX: 0, panY: 0,
  colorMode: 'net',
  hiBanks: new Set(), hiNets: new Set(),        // highlighted: balls in any of these banks or nets
  hidden: new Set(),                           // nets whose balls are drawn as empty circles and can't be picked
  hover: null, found: [], findQ: '', findI: 0,
  sel: [], mode: 'select', box: null,           // sel: selected balls; mode: what dragging does; box: while dragging
};

/* ---------------- file loading ---------------- */
const isTextName = name => /\.(csv|tsv|txt)$/i.test(name);
async function loadFile(file) {
  if (!confirmDiscard()) return;
  try {
    const { wb, source } = parseFile(file.name, new Uint8Array(await file.arrayBuffer()));
    openWorkbook(wb, file.name, true, { source });
  } catch (e) { alert('Could not read file: ' + e.message); }
}
// source: what export changes the edited cells in; null for formats that can only be written anew (.xls, .ods)
function parseFile(name, bytes) {
  if (isTextName(name)) return parseText(CsvPatch.decode(bytes), /\.tsv$/i.test(name) ? '\t' : ',');
  // cellNF/cellStyles keep number formats and column widths; bookVBA keeps macros in .xlsm
  const wb = XLSX.read(bytes, { type: 'array', cellNF: true, cellStyles: true, bookVBA: true });
  return { wb, source: /\.xls[xm]$/i.test(name) && XlsxPatch.isZip(bytes) ? { bytes } : null };
}
function parseText(decoded, fallbackSep = ',') {
  const sep = detectSep(decoded.text, fallbackSep);
  return { wb: XLSX.read(decoded.text, { type: 'string', raw: true, FS: sep }), source: { ...decoded, sep } };
}

// The separator that splits the first lines most consistently (quoted text is ignored). On a tie the comma
// loses: with another separator present in every line, the commas are decimal commas.
function detectSep(text, fallback) {
  const forced = /^\uFEFF?sep=(.)\r?\n/i.exec(text);
  if (forced) return forced[1];
  const seps = ['\t', ';', '|', ','], lines = [];
  let quoted = false, cur = {};
  for (const ch of text) {
    if (ch === '"') quoted = !quoted;
    else if (quoted) continue;
    else if (ch === '\n') { lines.push(cur); cur = {}; if (lines.length >= 20) break; }
    else if (seps.includes(ch)) cur[ch] = (cur[ch] || 0) + 1;
  }
  if (lines.length < 20) lines.push(cur);
  let best = fallback, bestScore = 0;
  for (const sep of seps) {
    const tally = new Map();
    for (const l of lines) if (l[sep]) tally.set(l[sep], (tally.get(l[sep]) || 0) + 1);
    const score = Math.max(0, ...tally.values());            // lines that agree on the number of columns
    if (score > bestScore) { bestScore = score; best = sep; }
  }
  return best;
}

function openWorkbook(wb, name, confirmed = false, { source = null, file = null } = {}) {
  if (!confirmed && !confirmDiscard()) return;
  Object.assign(S, { wb, source, file, fileName: name });
  $('#sourceBox').hidden = $('#fileBox').hidden = false;
  const sel = $('#sheet');
  sel.innerHTML = wb.SheetNames.map(n => `<option>${esc(n)}</option>`).join('');
  $('#sheetRow').style.display = wb.SheetNames.length > 1 ? '' : 'none';
  // pick the first sheet that looks like a ballout
  let best = wb.SheetNames[0], bestScore = -1;
  for (const n of wb.SheetNames) {
    const rows = sheetRows(n), h = detectHeader(rows);
    if (h.score > bestScore) { bestScore = h.score; best = n; }
  }
  sel.value = best;
  selectSheet(best);
}

// A newer version of the open file: keeps the sheet, columns and view if the table still looks the same.
function reopenWorkbook(wb, { source, file }) {
  const header = () => JSON.stringify([S.origin, S.headerRow && S.rows[S.headerRow - 1]]);
  const { sheet, headerRow } = S, before = header();
  if (!wb.SheetNames.includes(sheet)) { openWorkbook(wb, S.fileName, true, { source, file }); return; }
  Object.assign(S, { wb, source, file });
  $('#sheet').innerHTML = wb.SheetNames.map(n => `<option>${esc(n)}</option>`).join('');
  $('#sheet').value = sheet;
  $('#sheetRow').style.display = wb.SheetNames.length > 1 ? '' : 'none';
  S.rows = sheetRows(sheet); S.origin = sheetOrigin(sheet);
  if (headerRow > S.rows.length || header() !== before) { selectSheet(sheet); return; }
  S.nets = {}; S.volts = {}; clearHistory();
  refreshMapping(); rebuild(false);
}

// blank rows are kept so that rows[i] is sheet row origin.r + i (needed to write back)
function sheetRows(name) {
  return XLSX.utils.sheet_to_json(S.wb.Sheets[name], { header: 1, raw: true, defval: '', blankrows: true });
}
function sheetOrigin(name) {
  const ref = S.wb.Sheets[name]['!ref'];
  return ref ? XLSX.utils.decode_range(ref).s : { r: 0, c: 0 };
}

function selectSheet(name) {
  S.sheet = name;
  S.rows = sheetRows(name);
  S.origin = sheetOrigin(name);
  S.nets = {}; S.volts = {}; clearHistory();
  S.fromNames = false;
  updateDirty();
  const h = detectHeader(S.rows);
  S.headerRow = h.row;
  S.map = h.map;
  refreshMapping();
  rebuild(true);
  if (canUseNames()) askNames();
}

const MAP_IDS = [['x', '#mapX'], ['y', '#mapY'], ['pin', '#mapPin'], ['bank', '#mapBank'], ['name', '#mapName'], ['alt', '#mapAlt'], ['net', '#mapNet'], ['volt', '#mapVolt']];
const splitAlt = v => cellStr(v).split(/[,;\n]/).map(t => t.trim()).filter(Boolean);
const HDR = {
  x: /^(x|x[\s_.-]*(coord(inate)?|pos(ition)?|loc(ation)?)?\s*(\(.*\)|\[.*\])?|(pos|coord|loc)[\s_.-]*x)$/i,
  y: /^(y|y[\s_.-]*(coord(inate)?|pos(ition)?|loc(ation)?)?\s*(\(.*\)|\[.*\])?|(pos|coord|loc)[\s_.-]*y)$/i,
  pin: /^(pin|ball|pad|pin[\s_.-]*(no|num|number|id|#)|ball[\s_.-]*(no|num|number|id|#)|pad[\s_.-]*no)$/i,
  volt: /^(volt(s|age)?|v|vcco|vccio|vio|(io|bank)[\s_.-]*volt(age)?|volt(age)?[\s_.-]*\(v\))$/i,
  bank: /^(bank|io[\s_.-]*bank|bank[\s_.-]*(no|num|number|id|#|name)?)$/i,
  name: /^(name|signal|(pin|ball|pad|signal)[\s_.-]*name)$/i,
  alt: /^(alt|alts|alternates?|alt[\s_.-]*(func(tion)?s?|names?))$/i,
  net: /^(net|nets|net[\s_.-]*name|netname|connection)$/i,
};
function detectHeader(rows) {
  let best = { row: 0, score: 0, map: { x: 0, y: 1, pin: 2, bank: 3, name: -1, alt: -1, net: -1, volt: -1 } };
  for (let r = 0; r < Math.min(rows.length, 40); r++) {
    const map = { x: -1, y: -1, pin: -1, bank: -1, name: -1, alt: -1, net: -1, volt: -1 };
    rows[r].forEach((c, i) => {
      const s = String(c).trim();
      for (const k in HDR) if (map[k] < 0 && HDR[k].test(s)) { map[k] = i; break; }
    });
    const score = Object.values(map).filter(v => v >= 0).length;
    if (score > best.score) best = { row: r + 1, score, map };
  }
  if (best.score === 0) {
    // no header found: assume X,Y,Pin,Bank order; header row only if first row is non-numeric
    const first = rows[0] || [];
    best.row = isFinite(num(first[0])) ? 0 : 1;
  }
  const ncol = Math.max(0, ...rows.slice(0, 50).map(r => r.length));
  for (const k in best.map) if (best.map[k] >= ncol) best.map[k] = -1;
  return best;
}

const colName = i => colLetter(i + S.origin.c);      // column index in rows -> sheet letter
function colLetter(i) { let s = ''; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = (i - m - 1) / 26; } return s; }

function refreshMapping() {
  $('#headerRow').value = S.headerRow ? S.headerRow + S.origin.r : 0;   // shown as the sheet row number
  const hdr = S.headerRow > 0 ? S.rows[S.headerRow - 1] || [] : [];
  const ncol = Math.max(0, ...S.rows.slice(0, 200).map(r => r.length));
  const opts = ['<option value="-1">(none)</option>'];
  for (let i = 0; i < ncol; i++) {
    const h = String(hdr[i] ?? '').trim();
    opts.push(`<option value="${i}">${colName(i)}${h ? ' · ' + esc(h) : ''}</option>`);
  }
  for (const [k, id] of MAP_IDS) {
    const sel = $(id);
    sel.innerHTML = opts.join('');
    sel.value = S.map[k];
  }
}

/* ---------------- parsing ---------------- */
function num(v) {
  if (typeof v === 'number') return v;
  let s = String(v ?? '').trim().replace(/\s*(mm|mils?|um|µm|in)$/i, '');
  if (!s) return NaN;
  if (/^[+-]?\d+,\d+$/.test(s)) s = s.replace(',', '.');
  return Number(s);
}
const isJedec = s => [...s].every(ch => JEDEC.includes(ch));
const ALPHABET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
// All labels of one axis must use the same alphabet, or two rows could get the same index (I and J).
function axisAlphabet(values) {
  return values.map(v => cellStr(v).toUpperCase()).every(s => !/^[A-Z]{1,2}$/.test(s) || isJedec(s)) ? JEDEC : ALPHABET;
}
function letterIndex(s, alpha) {
  s = String(s).trim().toUpperCase();
  if (!/^[A-Z]+$/.test(s)) return NaN;
  if (!alpha || !isJedec(s)) alpha = isJedec(s) ? JEDEC : ALPHABET;
  let n = 0;
  for (const ch of s) n = n * alpha.length + alpha.indexOf(ch) + 1;
  return n;
}
const cellStr = v => String(v ?? '').trim();

// Positions on an even grid from ball names: A1 at the top left, seen from the top. null for other names.
function namePositions(names) {
  const MAX = 110;           // larger rows/columns aren't balls (e.g. mounting holes "MH1"), and would stretch the package
  const parsed = names.map(n => /^([A-Z]{1,2})0*([1-9]\d{0,2})$/.exec(cellStr(n).toUpperCase()));
  const named = parsed.filter(Boolean), odd = named.filter(p => !isJedec(p[1])).length;
  const alpha = odd > named.length * 0.02 ? ALPHABET : JEDEC;       // a few odd names don't change the row letters
  return parsed.map(p => {
    if (!p || (alpha === JEDEC && !isJedec(p[1]))) return null;
    const row = letterIndex(p[1], alpha), col = +p[2];
    return row > MAX || col > MAX ? null : { x: col, y: -row };
  });
}
const lacksXY = () => S.map.x < 0 || S.map.y < 0;
// How many rows have a ball name, if that is enough to draw a package from them
function countNames() {
  if (S.map.pin < 0) return null;
  const names = S.rows.slice(S.headerRow).map(r => cellStr(r[S.map.pin])).filter(Boolean);
  const good = namePositions(names).filter(Boolean).length;
  return good >= 2 && good >= names.length * 0.6 ? { good, all: names.length } : null;
}
const canUseNames = () => lacksXY() && !S.fromNames && !!countNames();
function askNames() {
  const { good, all } = countNames();
  $('#namesCount').textContent = good === all ? `All ${all} rows have a ball name.`
    : `${good} of ${all} rows have a ball name; the others are left out.`;
  if (!$('#namesDialog').open) $('#namesDialog').showModal();
}
$('#namesDraw').onclick = () => {
  $('#namesDialog').close();
  if (lacksXY()) { S.fromNames = true; rebuild(true); }
};
$('#namesCancel').onclick = () => $('#namesDialog').close();
$('#useNames').onclick = askNames;

function rebuild(fit) {
  const { map } = S;
  const selected = new Set(fit ? [] : S.sel.map(b => b.sheetRow));    // stays selected when the view stays
  S.balls = []; S.banks = []; S.bankIdx = new Map(); S.sel = [];
  typed.net = false;
  S.hover = null; S.found = []; S.findQ = ''; $('#findMsg').textContent = '';
  let msg = '';
  S.byName = lacksXY() && S.fromNames && map.pin >= 0;
  $('#stSkip').textContent = '';
  $('#useNames').hidden = !canUseNames();
  $('#srcConv').disabled = S.byName;                         // ball names always count from the top
  if (lacksXY() && !S.byName) {
    msg = 'Select the X and Y columns.';
  } else {
    const data = S.rows.slice(S.headerRow);
    // An axis that isn't numeric (e.g. row letters) is converted to an index.
    const xNum = data.every(r => cellStr(r[map.x]) === '' || isFinite(num(r[map.x])));
    const yNum = data.every(r => cellStr(r[map.y]) === '' || isFinite(num(r[map.y])));
    const xAlpha = axisAlphabet(data.map(r => r[map.x])), yAlpha = axisAlphabet(data.map(r => r[map.y]));
    const conv = (v, isNum, alpha) => isNum || isFinite(num(v)) ? num(v) : letterIndex(v, alpha);
    const named = S.byName ? namePositions(data.map(r => r[map.pin])) : null;
    let skipped = 0;
    data.forEach((r, i) => {
      let x, y;
      if (named) {
        if (!named[i]) { if (cellStr(r[map.pin]) !== '') skipped++; return; }
        ({ x, y } = named[i]);
      } else {
        const xv = r[map.x], yv = r[map.y];
        if (cellStr(xv) === '' && cellStr(yv) === '') return;
        x = conv(xv, xNum, xAlpha); y = conv(yv, yNum, yAlpha);
        if (!isFinite(x) || !isFinite(y)) { skipped++; return; }
        if (!yNum) y = -y;        // row letters run top → bottom
        if (S.yDown) y = -y;
      }
      const pin = map.pin >= 0 ? cellStr(r[map.pin]) : '';
      const bank = map.bank >= 0 ? cellStr(r[map.bank]) : '';
      const name = map.name >= 0 ? cellStr(r[map.name]) : '';
      const alt = map.alt >= 0 ? splitAlt(r[map.alt]) : [];
      const fileNet = map.net >= 0 ? cellStr(r[map.net]) : '';
      const fileVolt = map.volt >= 0 ? normV(r[map.volt]) : '';
      const rowNo = S.headerRow + i + 1;
      const sheetRow = S.origin.r + S.headerRow + i;
      S.balls.push({ x, y, pin, bank, name, alt, fileNet, fileVolt, row: r, rowNo, sheetRow });
    });
    $('#stSkip').textContent = skipped ? `${skipped} rows skipped (${named ? 'no ball name' : 'bad X/Y'})` : '';
    if (!S.balls.length) msg = named ? 'No ball names in the Pin column.' : 'No rows with valid X/Y in these columns.';
    else if (map.bank < 0) msg = 'No Bank column selected: voltages cannot be assigned.';
  }
  $('#srcMsg').textContent = msg;
  $('#srcMsg').className = msg ? 'warn' : 'hint';
  $('#empty').style.display = S.balls.length ? 'none' : 'flex';
  if (!S.balls.length) { $('#empty').style.display = S.wb ? 'none' : 'flex'; }

  // banks, natural sort
  const counts = new Map();
  for (const b of S.balls) if (b.bank !== '') counts.set(b.bank, (counts.get(b.bank) || 0) + 1);
  S.banks = [...counts.keys()].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  S.banks.forEach((b, i) => S.bankIdx.set(b, { i, count: counts.get(b), color: bankColor(i) }));

  const mixed = readFileVolts();
  if (mixed.length && !msg) {
    msg = `Mixed voltages in the file for bank ${mixed.join(', ')}: using the most common value (Export makes them consistent).`;
    $('#srcMsg').textContent = msg; $('#srcMsg').className = 'warn';
  }
  geometry();
  if (S.dups.length) {
    const list = S.dups.slice(0, 4).map(([a, b]) => `${a.pin || '?'}/${b.pin || '?'}`).join(', ');
    $('#srcMsg').textContent = ($('#srcMsg').textContent ? $('#srcMsg').textContent + ' ' : '') +
      `${S.dups.length} pair(s) of balls at the same position: ${list}${S.dups.length > 4 ? ', …' : ''}.`;
    $('#srcMsg').className = 'warn';
  }
  if (S.byName && S.balls.length) {
    $('#srcMsg').textContent = `No X/Y columns: drawn from the ball names, evenly spaced. ${$('#srcMsg').textContent}`.trim();
    $('#srcMsg').className = 'warn';
  }
  S.sel = S.balls.filter(b => selected.has(b.sheetRow));
  if (fit) { S.hiBanks.clear(); S.hiNets.clear(); S.hidden.clear(); }
  for (const b of S.hiBanks) if (!S.bankIdx.has(b)) S.hiBanks.delete(b);
  if (S.sel.length) highlightSelection();
  renderSel(); renderSide();
  updateDirty();
  updateStatus();
  if (fit) fitView(); else draw();
}

function geometry() {
  const B = S.balls;
  S.dups = [];
  if (!B.length) { S.bbox = null; return; }
  let x0 = Infinity, x1 = -Infinity, y0 = Infinity, y1 = -Infinity;
  for (const b of B) { x0 = Math.min(x0, b.x); x1 = Math.max(x1, b.x); y0 = Math.min(y0, b.y); y1 = Math.max(y1, b.y); }
  S.cx = (x0 + x1) / 2; S.cy = (y0 + y1) / 2;

  // Each ball's nearest-neighbour distance (sweep over x-sorted balls). A ball is drawn at 0.4x its own
  // distance, so variable-pitch packages never overlap; S.pitch is the median, used for margins and labels.
  const idx = B.map((_, i) => i).sort((a, b) => B[a].x - B[b].x);
  const nn = [];
  for (let k = 0; k < idx.length; k++) {
    const p = B[idx[k]]; let best = Infinity, bestQ = null;
    for (const dir of [-1, 1]) {
      for (let j = k + dir; j >= 0 && j < idx.length; j += dir) {
        const q = B[idx[j]], dx = q.x - p.x;
        if (dx * dx >= best * best) break;
        const d = Math.hypot(dx, q.y - p.y);
        if (d <= 1e-9) { if (dir > 0) S.dups.push([p, q]); continue; }
        if (d < best) { best = d; bestQ = q; }
      }
    }
    p.nn = best; p.nnBall = bestQ;
    if (isFinite(best)) nn.push(best);
  }
  nn.sort((a, b) => a - b);
  S.pitch = nn.length ? nn[nn.length >> 1] : 1;
  S.r = S.pitch * 0.4;
  // A ball's own pitch: its nearest-neighbour distance, but not larger than the main pitch unless it is
  // part of a coarser grid (see coarse()).
  // A coarser grid: the nearest neighbour is >= 1.2x the main pitch, lies straight along X or Y (a
  // checkerboard depopulation leaves diagonal neighbours, which don't count), and is itself that far from
  // its own nearest neighbour (isolated mounting/thermal balls don't count either).
  const coarse = b => {
    const q = b.nnBall;
    return b.nn >= 1.2 * S.pitch && q && q.nn >= b.nn * 0.85 &&
      Math.min(Math.abs(q.x - b.x), Math.abs(q.y - b.y)) < 0.1 * b.nn;
  };
  const own = b => !isFinite(b.nn) ? S.pitch : coarse(b) ? b.nn : Math.min(b.nn, S.pitch);
  S.pitchMin = Infinity; S.pitchMax = 0;
  for (const b of B) {
    const pb = own(b);
    b.r = 0.4 * pb;
    S.pitchMin = Math.min(S.pitchMin, pb); S.pitchMax = Math.max(S.pitchMax, pb);
  }
  const m = S.pitch * 0.5;
  S.bbox = { x0: Infinity, x1: -Infinity, y0: Infinity, y1: -Infinity };
  for (const b of B) {
    S.bbox.x0 = Math.min(S.bbox.x0, b.x - b.r - m); S.bbox.x1 = Math.max(S.bbox.x1, b.x + b.r + m);
    S.bbox.y0 = Math.min(S.bbox.y0, b.y - b.r - m); S.bbox.y1 = Math.max(S.bbox.y1, b.y + b.r + m);
  }

  // pin-1 marker: ball named A1 / 1
  S.pin1 = B.find(b => /^A0*1$/i.test(b.pin)) || B.find(b => /^0*1$/.test(b.pin)) || null;
  if (!S.pin1) {
    // A1 depopulated (chamfered corner): use the ball closest to it by name (A3, B2, C1 …)
    let best = Infinity;
    for (const b of B) {
      const m = /^([A-Za-z]+)(\d+)$/.exec(b.pin); if (!m) continue;
      const d = letterIndex(m[1]) + +m[2];
      if (d < best) { best = d; S.pin1 = b; }
    }
  }

  // row / column labels derived from pin names like "AB12"
  S.gridLabels = [];
  const parsed = B.map(b => /^([A-Za-z]+)\s*(\d+)$/.exec(b.pin));
  if (parsed.filter(Boolean).length > B.length * 0.6) {
    const groups = { L: new Map(), N: new Map() };
    parsed.forEach((p, i) => {
      if (!p) return;
      for (const [k, key] of [['L', p[1].toUpperCase()], ['N', String(+p[2])]]) {
        if (!groups[k].has(key)) groups[k].set(key, []);
        groups[k].get(key).push(B[i]);
      }
    });
    for (const k of ['L', 'N']) {
      // median position: a few stray balls (e.g. mounting balls "MH1") don't move a row/column
      let cents = [...groups[k]].map(([key, bs]) => ({ key, bs, x: median(bs.map(b => b.x)), y: median(bs.map(b => b.y)) }));
      if (cents.length < 2) continue;
      const vx = variance(cents.map(c => c.x)), vy = variance(cents.map(c => c.y));
      // Rows must share a Y (columns an X). A row/column with over 25 % of its balls off that line is
      // dropped; if over 10 % are dropped, the naming doesn't follow the geometry (e.g. separately
      // named islands) and the whole set of labels is left out.
      const tol = S.pitchMin * 0.25;
      const straight = cents.filter(c => c.bs.filter(b => Math.abs(vy > vx ? b.y - c.y : b.x - c.x) > tol).length <= c.bs.length * 0.25);
      if (straight.length < cents.length * 0.9) continue;
      cents = straight;
      cents.sort((a, b) => a.key.localeCompare(b.key, undefined, { numeric: true }));
      const off = S.pitch * 0.75;
      for (const c of cents) {
        const { x0: bx0, x1: bx1, y0: by0, y1: by1 } = S.bbox;   // just outside the package outline
        if (vy > vx) { S.gridLabels.push({ t: c.key, x: bx0 - off, y: c.y }, { t: c.key, x: bx1 + off, y: c.y }); }
        else { S.gridLabels.push({ t: c.key, x: c.x, y: by1 + off }, { t: c.key, x: c.x, y: by0 - off }); }
      }
    }
  }
}
function median(a) { const s = [...a].sort((x, y) => x - y), m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; }
function variance(a) { const m = a.reduce((s, v) => s + v, 0) / a.length; return a.reduce((s, v) => s + (v - m) ** 2, 0) / a.length; }

/* ---------------- colors ---------------- */
function hsl2hex(h, s, l) {
  s /= 100; l /= 100;
  const f = n => { const k = (n + h / 30) % 12, a = s * Math.min(l, 1 - l);
    return Math.round(255 * (l - a * Math.max(-1, Math.min(k - 3, 9 - k, 1)))).toString(16).padStart(2, '0'); };
  return '#' + f(0) + f(8) + f(4);
}
function bankColor(i) { return hsl2hex((i * 137.508 + 200) % 360, 62, 60); }
function normV(v) {
  const s = String(v ?? '').trim().replace(/\s*v$/i, '');
  if (s === '') return '';
  const n = Number(s.replace(',', '.'));
  return isFinite(n) ? String(n) : s;
}
function hashColor(str) {
  let h = 0; for (const ch of str) h = (h * 31 + ch.charCodeAt(0)) >>> 0;
  return hsl2hex(h % 360, 55, 62);
}
function ballColor(b) {
  if (S.colorMode === 'net') { const n = netOf(b); return n ? hashColor(n) : UNSET; }
  const bi = S.bankIdx.get(b.bank);
  return bi ? bi.color : UNSET;
}
function textOn(hex) {
  const n = parseInt(hex.slice(1), 16), r = n >> 16, g = (n >> 8) & 255, b = n & 255;
  return (0.299 * r + 0.587 * g + 0.114 * b) > 140 ? '#0b0d12' : '#e8ecf2';
}
const fmtV = v => v === '' || v == null ? '' : (isFinite(Number(v)) ? v + ' V' : v);

/* ---------------- view transform ---------------- */
const cv = $('#cv'), ctx = cv.getContext('2d');
let W = 0, H = 0, DPR = 1;
const ROT = { 0: [1, 0], 90: [0, -1], 180: [-1, 0], 270: [0, 1] };   // clockwise on screen
const mirrored = () => (S.byName ? 'top' : S.srcSide) !== S.dispSide;

function toScreen(x, y) {
  let dx = x - S.cx, dy = y - S.cy;
  if (mirrored()) dx = -dx;
  const [c, s] = ROT[S.rot];
  const rx = dx * c - dy * s, ry = dx * s + dy * c;
  return [W / 2 + S.panX + rx * S.scale, H / 2 + S.panY - ry * S.scale];
}
function toData(sx, sy) {
  const rx = (sx - W / 2 - S.panX) / S.scale, ry = -(sy - H / 2 - S.panY) / S.scale;
  const [c, s] = ROT[S.rot];
  let dx = rx * c + ry * s; const dy = -rx * s + ry * c;
  if (mirrored()) dx = -dx;
  return [dx + S.cx, dy + S.cy];
}

function resize() {
  const r = cv.getBoundingClientRect();
  DPR = window.devicePixelRatio || 1;
  W = r.width; H = r.height;
  cv.width = Math.round(W * DPR); cv.height = Math.round(H * DPR);
  draw();
}
function fitView() {
  if (!S.bbox) { draw(); return; }
  const { x0, x1, y0, y1 } = S.bbox;
  const pad = S.gridLabels.length ? S.pitch * 1.2 : 0;
  const swap = S.rot === 90 || S.rot === 270;
  const w = (x1 - x0) + 2 * pad, h = (y1 - y0) + 2 * pad;
  const [sw, sh] = swap ? [h, w] : [w, h];
  // above and below there is room for the view badge and the X/Y arrows, so they don't cover the labels
  S.scale = Math.min((W - 40) / sw, (H - 2 * COMPASS) / sh);
  S.panX = 0; S.panY = 0;
  draw();
}

/* ---------------- drawing ---------------- */
function draw() {
  ctx.setTransform(DPR, 0, 0, DPR, 0, 0);
  ctx.fillStyle = '#0f1115'; ctx.fillRect(0, 0, W, H);
  drawCompass();
  const badge = $('#viewBadge');
  badge.textContent = (S.dispSide === 'top' ? 'Top view' : 'Bottom view') + (S.rot ? ` · ${S.rot}°` : '');
  badge.className = S.dispSide;
  badge.hidden = !S.balls.length;
  if (!S.balls.length || !S.bbox) return;

  // package outline
  const { x0, x1, y0, y1 } = S.bbox;
  const corners = [[x0, y0], [x1, y0], [x1, y1], [x0, y1]].map(p => toScreen(...p));
  ctx.beginPath(); corners.forEach((p, i) => i ? ctx.lineTo(...p) : ctx.moveTo(...p)); ctx.closePath();
  ctx.fillStyle = '#171b22'; ctx.fill();
  ctx.strokeStyle = '#3a4250'; ctx.lineWidth = 1; ctx.stroke();

  const rpx = S.r * S.scale;

  // pin-1 corner marker
  if (S.pin1) {
    const p = toScreen(S.pin1.x, S.pin1.y);
    let ci = 0, bd = Infinity;
    corners.forEach((c, i) => { const d = Math.hypot(c[0] - p[0], c[1] - p[1]); if (d < bd) { bd = d; ci = i; } });
    const c = corners[ci], a = corners[(ci + 1) % 4], b = corners[(ci + 3) % 4];
    const L = Math.min(S.pitch * 0.8 * S.scale, 40);
    const u = (q) => { const dx = q[0] - c[0], dy = q[1] - c[1], n = Math.hypot(dx, dy) || 1; return [c[0] + dx / n * L, c[1] + dy / n * L]; };
    ctx.beginPath(); ctx.moveTo(...c); ctx.lineTo(...u(a)); ctx.lineTo(...u(b)); ctx.closePath();
    ctx.fillStyle = '#c9d1dc'; ctx.fill();
  }

  // row / column labels
  if (S.gridLabels.length) {
    const fs = Math.max(8, Math.min(14, rpx * 0.9));
    if (rpx > 3) {
      ctx.fillStyle = '#7d8696'; ctx.font = `${fs}px ${getComputedStyle(document.body).getPropertyValue('--mono')}`;
      ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
      // skip a label that would overlap one already drawn (dense packages zoomed out show every 2nd, 3rd…)
      const drawn = [];
      for (const g of S.gridLabels) {
        const [sx, sy] = toScreen(g.x, g.y), w = ctx.measureText(g.t).width + 4, h = fs + 2;
        if (drawn.some(d => Math.abs(d.x - sx) * 2 < d.w + w && Math.abs(d.y - sy) * 2 < d.h + h)) continue;
        drawn.push({ x: sx, y: sy, w, h });
        ctx.fillText(g.t, sx, sy);
      }
    }
  }

  // balls (each with its own radius)
  const highlighting = S.hiBanks.size + S.hiNets.size > 0;
  const mono = getComputedStyle(document.body).getPropertyValue('--mono');
  ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
  for (const b of S.balls) {
    const r = Math.max(b.r * S.scale, 0.8);
    const [sx, sy] = toScreen(b.x, b.y);
    if (sx < -r || sy < -r || sx > W + r || sy > H + r) continue;
    if (isHidden(b)) {
      ctx.globalAlpha = 1;
      ctx.beginPath(); ctx.arc(sx, sy, r, 0, Math.PI * 2);
      ctx.lineWidth = 1; ctx.strokeStyle = '#2c3440'; ctx.stroke();
      continue;
    }
    const dim = highlighting && !S.hiBanks.has(b.bank) && !S.hiNets.has(netOf(b));
    ctx.globalAlpha = dim ? 0.22 : 1;
    const col = ballColor(b);
    ctx.beginPath(); ctx.arc(sx, sy, r, 0, Math.PI * 2);
    ctx.fillStyle = col; ctx.fill();
    if (highlighting && !dim && r > 2) { ctx.lineWidth = 1.5; ctx.strokeStyle = '#ffffff'; ctx.stroke(); }
    const t = r >= 9 ? netOf(b) || b.pin : '';     // a ball shows its net once it has one, else its pin
    if (t) {
      ctx.fillStyle = textOn(col);
      let f = Math.max(7, Math.min(13, r * 0.62));
      ctx.font = `600 ${f}px ${mono}`;
      const w = ctx.measureText(t).width, maxW = r * 1.85;
      if (w > maxW) { f *= maxW / w; ctx.font = `600 ${f}px ${mono}`; }
      ctx.fillText(t, sx, sy + 0.5);
    }
  }
  ctx.globalAlpha = 1;

  const rings = S.found.map(b => [b, '#ff5d8f', 3]);
  rings.push([S.hover, '#ffffff', 2], ...S.sel.map(b => [b, '#4fa3ff', 3]));
  for (const [b, color, w] of rings) {
    if (!b) continue;
    const [sx, sy] = toScreen(b.x, b.y);
    ctx.beginPath(); ctx.arc(sx, sy, Math.max(b.r * S.scale, 0.8) + 3, 0, Math.PI * 2);
    ctx.lineWidth = w; ctx.strokeStyle = color; ctx.stroke();
  }
  if (S.box) {
    const [a, b, c, d] = S.box;
    ctx.fillStyle = 'rgba(79,163,255,.15)'; ctx.fillRect(a, b, c - a, d - b);
    ctx.lineWidth = 1; ctx.strokeStyle = '#4fa3ff'; ctx.strokeRect(a, b, c - a, d - b);
  }
}

const COMPASS = 48;
function drawCompass() {
  const c = $('#compass'), g = c.getContext('2d'), d = window.devicePixelRatio || 1;
  if (c.width !== Math.round(COMPASS * d)) { c.width = c.height = Math.round(COMPASS * d); c.style.width = c.style.height = COMPASS + 'px'; }
  g.setTransform(d, 0, 0, d, 0, 0); g.clearRect(0, 0, COMPASS, COMPASS);
  if (!S.balls.length) return;
  const dir = (dx, dy) => {
    const save = [S.scale, S.panX, S.panY]; S.scale = 1; S.panX = 0; S.panY = 0;
    const a = toScreen(S.cx, S.cy), b = toScreen(S.cx + dx, S.cy + dy);
    [S.scale, S.panX, S.panY] = save;
    return [b[0] - a[0], b[1] - a[1]];
  };
  const x = dir(1, 0), y = dir(0, S.yDown && !S.byName ? -1 : 1);
  const o = [0, 1].map(i => COMPASS / 2 - 13 * (x[i] + y[i]));      // so that both arrows are centered, whichever way they point
  for (const [lbl, v, col] of [['X', x, '#ef6f6f'], ['Y', y, '#6fd08c']]) {
    const e = [o[0] + v[0] * 20, o[1] + v[1] * 20];
    g.strokeStyle = g.fillStyle = col; g.lineWidth = 2;
    g.beginPath(); g.moveTo(...o); g.lineTo(...e); g.stroke();
    const ang = Math.atan2(v[1], v[0]);
    g.beginPath(); g.moveTo(...e);
    g.lineTo(e[0] - 6 * Math.cos(ang - 0.45), e[1] - 6 * Math.sin(ang - 0.45));
    g.lineTo(e[0] - 6 * Math.cos(ang + 0.45), e[1] - 6 * Math.sin(ang + 0.45)); g.fill();
    g.font = '11px ui-monospace, monospace'; g.textAlign = 'center'; g.textBaseline = 'middle';
    g.fillText(lbl, o[0] + v[0] * 28, o[1] + v[1] * 28);
  }
}

/* ---------------- interaction ---------------- */
const isHidden = b => S.hidden.has(netOf(b));
function hit(sx, sy) {
  const [x, y] = toData(sx, sy);
  let best = null, bd = Infinity;
  for (const b of S.balls) {
    if (isHidden(b)) continue;
    const d = (b.x - x) ** 2 + (b.y - y) ** 2;
    if (d <= Math.max(b.r, 3 / S.scale) ** 2 && d < bd) { bd = d; best = b; }
  }
  return best;
}

// Dragging draws a selection box or moves the view, depending on the Select / Move switch.
let drag = null;
cv.addEventListener('pointerdown', e => {
  if (e.button !== 0) return;
  drag = { x: e.offsetX, y: e.offsetY, px: S.panX, py: S.panY, moved: false };
  cv.setPointerCapture(e.pointerId);
});
cv.addEventListener('pointermove', e => {
  if (drag) {
    const dx = e.offsetX - drag.x, dy = e.offsetY - drag.y;
    if (!drag.moved && Math.hypot(dx, dy) > 4) { drag.moved = true; S.hover = null; hideTip(); if (S.mode === 'move') cv.classList.add('dragging'); }
    if (drag.moved) {
      if (S.mode === 'move') { S.panX = drag.px + dx; S.panY = drag.py + dy; } else S.box = [drag.x, drag.y, e.offsetX, e.offsetY];
      draw(); return;
    }
  }
  const b = hit(e.offsetX, e.offsetY);
  if (b !== S.hover) { S.hover = b; draw(); }
  cv.classList.toggle('over', !!b);
  b ? showTip(b, e.offsetX, e.offsetY) : hideTip();
  if (S.balls.length && !S.byName) { let [x, y] = toData(e.offsetX, e.offsetY); if (S.yDown) y = -y; $('#stCursor').textContent = `x ${fmtN(x)}  y ${fmtN(y)}`; }
});
cv.addEventListener('pointerup', e => {
  if (!drag) return;
  const { moved } = drag, box = S.box, add = e.ctrlKey || e.metaKey || e.shiftKey;
  drag = null; S.box = null; cv.classList.remove('dragging');
  if (moved && S.mode === 'move') return;
  if (moved) {
    const [x0, y0, x1, y1] = box, between = (v, a, b) => v >= Math.min(a, b) && v <= Math.max(a, b);
    const inside = S.balls.filter(b => { if (isHidden(b)) return false; const [sx, sy] = toScreen(b.x, b.y); return between(sx, x0, x1) && between(sy, y0, y1); });
    select(add ? [...new Set([...S.sel, ...inside])] : inside);
    return;
  }
  const b = hit(e.offsetX, e.offsetY);
  if (b) select(!add ? [b] : S.sel.includes(b) ? S.sel.filter(o => o !== b) : [...S.sel, b]);
  else if (!add) select([]);
});
cv.addEventListener('pointercancel', () => { drag = null; S.box = null; cv.classList.remove('dragging'); draw(); });
cv.addEventListener('pointerleave', () => { if (!drag) { S.hover = null; hideTip(); draw(); } });
cv.addEventListener('wheel', e => {
  e.preventDefault();
  zoom(Math.exp(-e.deltaY * (e.deltaMode ? 0.05 : 0.0015)), e.offsetX, e.offsetY);
}, { passive: false });
function zoom(f, x = W / 2, y = H / 2) {
  if (!S.balls.length) return;
  const k = Math.max(0.05, Math.min(200, f)), mx = x - W / 2, my = y - H / 2;
  S.panX = mx - (mx - S.panX) * k; S.panY = my - (my - S.panY) * k; S.scale *= k;
  draw();
}

const fmtN = v => (Math.round(v * 1000) / 1000).toString();

function showTip(b, x, y) {
  const tip = $('#tip');
  const hdr = S.headerRow > 0 ? S.rows[S.headerRow - 1] : [];
  const used = new Set(Object.values(S.map));
  let extra = '';
  b.row.forEach((v, i) => {
    if (used.has(i) || cellStr(v) === '') return;
    extra += `<tr><td>${esc(cellStr(hdr[i]) || colName(i))}</td><td>${esc(cellStr(v))}</td></tr>`;
  });
  const v = voltOf(b.bank);
  const net = netOf(b);
  tip.innerHTML = `<b>${esc(b.pin || '(no pin)')}</b>` + (b.name ? ` <b>${esc(b.name)}</b>` : '') +
    altHtml(b) +
    `<table><tr><td>Net</td><td>${net ? '<b>' + esc(net) + '</b>' : '<span class="unset">unset</span>'}</td></tr>` +
    `<tr><td>Bank</td><td>${esc(b.bank || '—')}</td></tr>` +
    `<tr><td>Voltage</td><td>${v ? esc(fmtV(v)) : '<span class="unset">unset</span>'}</td></tr>` +
    (S.byName ? '' : `<tr><td>X, Y</td><td>${esc(cellStr(b.row[S.map.x]))}, ${esc(cellStr(b.row[S.map.y]))}</td></tr>`) + `${extra}</table>`;
  tip.style.display = 'block';
  const tw = tip.offsetWidth, th = tip.offsetHeight;
  tip.style.left = (x + 16 + tw > W ? x - tw - 12 : x + 16) + 'px';
  tip.style.top = Math.min(y + 14, H - th - 4) + 'px';
}
function altHtml(b) {
  if (!b.alt.length) return '';
  const q = S.findQ;
  return `<div class="alts" title="Alt names">${b.alt.map(a => `<span${q && a.toUpperCase().includes(q) ? ' class="hit"' : ''}>${esc(a)}</span>`).join('')}</div>`;
}
function hideTip() { $('#tip').style.display = 'none'; }

/* ---------------- selected balls: set their net ---------------- */
$('#voltPresets').innerHTML = PRESETS.map(v => `<option value="${v}">`).join('');
function select(balls, focus = true) {
  commitTyped();
  hideTip();
  S.sel = balls;
  highlightSelection();
  renderSel(); renderSide(); scrollBankIntoView(); draw();
  if (balls.length && focus) $('#netInput').focus();
}
// highlights the bank of the selected balls, also in the list, where its voltage is set
function highlightSelection() {
  const bank = commonBank();
  S.hiBanks = new Set(bank !== null ? [bank] : []); S.hiNets = new Set();
}
// the bank of the selected balls, if they are all in the same one
function commonBank() {
  const bank = S.sel.length ? S.sel[0].bank : '';
  return bank !== '' && S.sel.every(b => b.bank === bank) ? bank : null;
}
function renderSel() {
  const { sel } = S;
  $('#selCount').textContent = !sel.length ? 'click a ball or drag a box' : sel.length > 1 ? `${sel.length} balls` : sel[0].pin || '#' + sel[0].rowNo;
  $('#selNone').hidden = !sel.length;
  for (const id of ['#netInput', '#netApply', '#netClear']) $(id).disabled = !sel.length;
  if (!sel.length) {
    $('#netInput').value = $('#netInput').placeholder = '';
    return;
  }
  const nets = new Set(sel.map(netOf));
  if (!typed.net) $('#netInput').value = nets.size === 1 ? [...nets][0] : '';
  $('#netInput').placeholder = nets.size > 1 ? 'Different nets' : '';
  const names = new Set(S.balls.map(netOf).filter(Boolean));  // suggest nets already used
  $('#netNames').innerHTML = [...names].sort().map(n => `<option value="${esc(n)}">`).join('');
}

// What is typed is applied by Enter, Set or going on to something else; only Escape discards it.
const typed = { net: false };
function commitTyped() {
  const { net } = typed, n = $('#netInput').value.trim();
  typed.net = false;
  // an empty field over different nets says nothing: only Clear empties them
  if (net && S.sel.length && (n || S.sel.length === 1)) setNet(S.sel, n);
}
function discardTyped() { typed.net = false; renderSel(); }
$('#netInput').addEventListener('input', () => { typed.net = true; });
$('#netInput').addEventListener('keydown', e => {
  if (e.key === 'Enter') { commitTyped(); renderSel(); e.target.blur(); }
  if (e.key === 'Escape') { discardTyped(); e.target.blur(); }
  if (e.key === 'Enter' || e.key === 'Escape') e.stopPropagation();
});
$('#netInput').addEventListener('blur', e => { if (e.relatedTarget && e.relatedTarget.id !== 'netClear') { commitTyped(); renderSel(); } });
$('#netApply').onclick = () => { if ($('#netInput').value.trim()) typed.net = true; commitTyped(); renderSel(); };
$('#netClear').onclick = () => { typed.net = false; setNet(S.sel, ''); };
$('#selNone').onclick = () => select([]);

/* ---------------- nets and voltages: changes, undo ---------------- */
function netOf(b) { return Object.prototype.hasOwnProperty.call(S.nets, b.sheetRow) ? S.nets[b.sheetRow] : b.fileNet; }
function putNet(b, net) { if (net === b.fileNet) delete S.nets[b.sheetRow]; else S.nets[b.sheetRow] = net; }
function putVolt(bank, v) { if (v === (S.fileVolts[bank] || '')) delete S.volts[bank]; else S.volts[bank] = v; }
function setNet(balls, net) {
  net = String(net ?? '').trim();
  const nets = [].concat(balls).filter(b => netOf(b) !== net).map(b => ({ row: b.sheetRow, from: netOf(b), to: net }));
  const what = nets.length === 1 ? 'the net of 1 ball' : `the net of ${nets.length} balls`;
  if (nets.length) change({ nets, volts: [], what });
}
function setVolt(bank, v) {
  v = normV(v);
  if (v !== voltOf(bank)) change({ nets: [], volts: [{ bank, from: voltOf(bank), to: v }], what: `the voltage of bank ${bank}` });
}
// Undo steps hold values, not differences to the file, so they stay valid when the file is saved.
const steps = { undo: [], redo: [] };
function change(step) { steps.undo.push(step); steps.redo = []; applyStep(step, 'to'); }
function applyStep({ nets, volts }, side) {
  const byRow = new Map(S.balls.map(b => [b.sheetRow, b]));
  for (const n of nets) if (byRow.has(n.row)) putNet(byRow.get(n.row), n[side]);
  for (const v of volts) putVolt(v.bank, v[side]);
  renderSel(); renderSide(); updateDirty(); draw();
}
function undo() { commitTyped(); const s = steps.undo.pop(); if (s) { steps.redo.push(s); applyStep(s, 'from'); } }
function redo() { commitTyped(); const s = steps.redo.pop(); if (s) { steps.undo.push(s); applyStep(s, 'to'); } }
function clearHistory() { steps.undo = []; steps.redo = []; updateHistory(); }
function updateHistory() {
  for (const [k, name, keys] of [['undo', 'Undo', 'Ctrl+Z'], ['redo', 'Redo', 'Ctrl+Y']]) {
    const s = steps[k].at(-1);
    $('#' + k).disabled = !s;
    $('#' + k).title = `${name}${s ? ' the change to ' + s.what : ''} (${keys})`;
  }
}
$('#undo').onclick = undo;
$('#redo').onclick = redo;

/* ---------------- side panel ---------------- */
function renderSide() {
  const el = $('#banks');
  $('#bankHead').hidden = !S.banks.length;
  $('#bankCount').textContent = S.banks.length || '';
  if (!S.banks.length) {
    el.innerHTML = `<div class="hint">${S.balls.length ? 'No banks found.' : 'No file open.'}</div>`;
  } else {
    // Rows are only recreated when the banks change; otherwise they are updated in place, to keep the focus.
    const same = el.children.length === S.banks.length && S.banks.every((b, i) => el.children[i].dataset.b === b);
    if (!same) {
      el.innerHTML = S.banks.map(b => `<div class="bank" data-b="${esc(b)}" title="Highlight bank ${esc(b)} (Ctrl+click to add or remove it)">
        <span class="sw"></span><span class="nm">${esc(b)}</span>
        <span class="ct"></span>
        <input type="text" placeholder="–" data-b="${esc(b)}" list="voltPresets" title="Voltage for all balls in bank ${esc(b)}"></div>`).join('');
    }
    S.banks.forEach((b, i) => {
      const row = el.children[i], bi = S.bankIdx.get(b), v = voltOf(b), input = row.querySelector('input');
      row.classList.toggle('sel', S.hiBanks.has(b));
      row.querySelector('.sw').style.background = bi.color;
      row.querySelector('.ct').textContent = bi.count;
      if (input !== document.activeElement) input.value = v;   // don't overwrite what is being typed
    });
  }
  const byN = new Map();
  for (const b of S.balls) { const n = netOf(b); if (n) { if (!byN.has(n)) byN.set(n, []); byN.get(n).push(b.pin || '#' + b.rowNo); } }
  const ns = [...byN.keys()].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  const assigned = [...byN.values()].reduce((t, l) => t + l.length, 0);
  $('#netCount').textContent = S.balls.length ? `${assigned} of ${S.balls.length} balls` : '';
  for (const n of S.hiNets) if (!byN.has(n)) S.hiNets.delete(n);     // no ball has it any more
  for (const n of S.hidden) if (!byN.has(n)) S.hidden.delete(n);
  // what is selected or highlighted is always shown
  for (const n of [...S.sel.map(netOf), ...S.hiNets]) S.hidden.delete(n);
  $('#banksAll').hidden = !S.hiBanks.size; $('#netsAll').hidden = !S.hiNets.size && !S.hidden.size;
  $('#netlist').innerHTML = ns.map(n => {
    const pins = byN.get(n), off = S.hidden.has(n), label = `${off ? 'Show' : 'Hide'} ${esc(n)}`;
    return `<div class="vrow${S.hiNets.has(n) ? ' sel' : ''}${off ? ' off' : ''}" data-n="${esc(n)}" title="Highlight ${esc(n)} (Ctrl+click to add or remove it)"><span class="sw" style="background:${hashColor(n)}"></span>
      <span class="v">${esc(n)}</span>
      <span class="b">${pins.length > 2 ? pins.length + ' balls' : pins.map(esc).join(', ')}</span>
      <button class="eye" title="${label}" aria-label="${label}">${off ? EYE_OFF : EYE}</button></div>`;
  }).join('') || '<div class="hint">No nets yet.</div>';
}
const eye = extra => `<svg viewBox="0 0 24 24" width="15" height="15"><path d="M2 12s4-7 10-7 10 7 10 7-4 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/>${extra}</svg>`;
const EYE = eye(''), EYE_OFF = eye('<path d="M4 20 20 4"/>');
// A click highlights only this one (or nothing, if it already was the only one); Ctrl+click adds or removes it.
function clickHighlight(e, which, key) {
  const { hiBanks, hiNets } = S, add = e.ctrlKey || e.metaKey;
  const only = hiBanks.size + hiNets.size === 1 && S[which].has(key) && !S.sel.length;
  select([]);                                                // also ends the highlight
  if (add) {
    Object.assign(S, { hiBanks, hiNets });
    if (!S[which].delete(key)) S[which].add(key);
  } else if (!only) S[which].add(key);
  renderSide(); draw();
}
$('#banksAll').onclick = $('#netsAll').onclick = () => { S.hidden.clear(); select([]); };
function toggleHidden(n) {
  if (!S.hidden.delete(n)) {
    const rest = S.sel.filter(b => netOf(b) !== n);
    if (rest.length < S.sel.length) select(rest, false);
    S.hiNets.delete(n);
    S.hidden.add(n);
  }
  S.hover = null; renderSide(); draw();
}
$('#netlist').addEventListener('click', e => {
  const n = e.target.closest('.vrow')?.dataset.n; if (n == null) return;
  if (e.target.closest('.eye')) { toggleHidden(n); return; }
  clickHighlight(e, 'hiNets', n);
});
$('#banks').addEventListener('click', e => {
  if (e.target.tagName === 'INPUT') return;
  const row = e.target.closest('.bank'); if (!row) return;
  const b = row.dataset.b;
  clickHighlight(e, 'hiBanks', b);
});
$('#banks').addEventListener('change', e => {
  const b = e.target.dataset.b; if (b == null) return;
  setVolt(b, e.target.value);
  e.target.value = voltOf(b);
});
$('#banks').addEventListener('keydown', e => {
  if (e.key === 'Enter' && e.target.tagName === 'INPUT') e.target.blur();
  e.stopPropagation();
});
function scrollBankIntoView() {
  const el = [...$('#banks').children].find(c => S.hiBanks.has(c.dataset.b));
  if (el) el.scrollIntoView({ block: 'nearest' });
}

function updateStatus() {
  $('#stBalls').textContent = S.balls.length ? `${S.balls.length} balls · ${S.banks.length} banks` : '';
  const vp = S.pitchMax > S.pitchMin * 1.15;   // more than ~15 % spread: variable pitch
  $('#stPitch').textContent = S.balls.length < 2 ? '' : S.byName ? 'drawn from ball names'
    : vp ? `variable pitch ${fmtN(S.pitchMin)}–${fmtN(S.pitchMax)}` : `pitch ≈ ${fmtN(S.pitch)}`;
  if (!S.balls.length || S.byName) $('#stCursor').textContent = '';
}

/* ---------------- voltages (per bank) ---------------- */
function voltOf(bank) { return Object.prototype.hasOwnProperty.call(S.volts, bank) ? S.volts[bank] : (S.fileVolts[bank] || ''); }
// The file repeats the bank voltage on every ball; take the most common value per bank.
function readFileVolts() {
  const tally = new Map();
  for (const b of S.balls) {
    if (b.bank === '' || !b.fileVolt) continue;
    if (!tally.has(b.bank)) tally.set(b.bank, new Map());
    const t = tally.get(b.bank); t.set(b.fileVolt, (t.get(b.fileVolt) || 0) + 1);
  }
  S.fileVolts = {};
  const mixed = [];
  for (const [bank, t] of tally) {
    S.fileVolts[bank] = [...t].sort((x, y) => y[1] - x[1])[0][0];
    if (t.size > 1) mixed.push(bank);
  }
  return mixed;
}

/* ---------------- changes not yet exported ---------------- */
const pendingCount = () => Object.keys(S.nets).length + Object.keys(S.volts).length;
function updateDirty() {
  const n = pendingCount();
  $('#fname').textContent = S.fileName;
  $('#changes').textContent = n ? `${n} change${n > 1 ? 's' : ''} not ${canSave() ? 'saved' : 'exported'}` : 'No changes';
  $('#changes').className = n ? 'warn' : 'hint';
  updateHistory();
  $('#fname').title = S.file ? S.file.path : '';
  $('#export').classList.toggle('primary', n > 0 && !canSave());
  $('#save').classList.toggle('primary', n > 0 && canSave());
  $('#save').disabled = !canSave() || !S.balls.length;
}
// Whether the file can be changed in place (desktop app; .xls and .ods can only be exported)
const canSave = () => !!(S.file && S.source);
function confirmDiscard() {
  commitTyped();
  return !pendingCount() || confirm(`${S.fileName} has ${pendingCount()} change(s) that were not ${canSave() ? 'saved' : 'exported'}. Discard them?`);
}
window.addEventListener('beforeunload', e => { commitTyped(); if (pendingCount()) { e.preventDefault(); e.returnValue = ''; } });

/* ---------------- export: a copy of the file with Net and Voltage filled in ---------------- */
const BOOK_TYPES = { xlsx: 'xlsx', xlsm: 'xlsm', xlsb: 'xlsb', xls: 'biff8', ods: 'ods' };
const extOf = name => (/\.([^.]+)$/.exec(name) || [, ''])[1].toLowerCase();

// The cells that have to change to hold the current nets and voltages, and the Net/Voltage columns.
function collectEdits() {
  const ws = S.wb.Sheets[S.sheet], U = XLSX.utils;
  const range = U.decode_range(ws['!ref'] || 'A1'), last = range.e.c;
  let next = last + 1;                                       // new columns go after the last used one
  // a missing column (-1) is only added when there is something to put into it
  const netCol = S.map.net >= 0 ? S.map.net + S.origin.c : S.balls.some(netOf) ? next++ : -1;
  const voltCol = S.map.volt >= 0 ? S.map.volt + S.origin.c : S.banks.some(voltOf) ? next++ : -1;
  const edits = [];
  const at = (r, c) => ws[U.encode_cell({ r, c })];
  // unchanged cells are left alone, with any formula and way of writing it ("1.80", "1.8 V")
  const put = (r, c, v, norm = cellStr) => {
    if (norm(at(r, c)?.v) === norm(v)) return;
    // a cell in a new column looks like the last one in its row, unless that has a number or date format
    edits.push({ r, c, v, like: c > last && at(r, last)?.t !== 'n' && at(r, last)?.t !== 'd' ? last : -1 });
  };
  if (S.headerRow > 0) {
    const hr = S.origin.r + S.headerRow - 1;
    if (S.map.net < 0 && netCol >= 0) put(hr, netCol, 'Net');
    if (S.map.volt < 0 && voltCol >= 0) put(hr, voltCol, 'Voltage');
  }
  for (const b of S.balls) {
    if (netCol >= 0) put(b.sheetRow, netCol, netOf(b));
    if (voltCol < 0 || b.bank === '') continue;                              // no bank: leave its voltage cell as it is
    const v = voltOf(b.bank);
    put(b.sheetRow, voltCol, v !== '' && isFinite(Number(v)) ? Number(v) : v, normV);
  }
  return { edits, netCol, voltCol };
}
// Puts them into a sheet in memory.
function applyEdits(ws, { edits, netCol, voltCol }) {
  const U = XLSX.utils;
  for (const { r, c, v } of edits) {
    const addr = U.encode_cell({ r, c }), z = ws[addr]?.z;
    if (v === '') delete ws[addr];
    else ws[addr] = { t: typeof v === 'number' ? 'n' : 's', v, ...(z ? { z } : {}) };
  }
  const range = U.decode_range(ws['!ref'] || 'A1');
  range.e.c = Math.max(range.e.c, netCol, voltCol);
  ws['!ref'] = U.encode_range(range);
}
function sheetFormulas() {
  const out = {}, ws = S.wb.Sheets[S.sheet];
  for (const a in ws) if (a[0] !== '!' && ws[a].f) out[a] = ws[a].f;
  return out;
}

// The file with the current nets and voltages in it. Changes nothing yet, see finishExport().
function buildFile() {
  commitTyped();
  const cols = collectEdits(), src = S.source;
  const built = { cols, nets: { ...S.nets }, volts: { ...S.volts }, wb: S.wb, sheet: S.sheet };
  if (src?.bytes) {
    const bytes = cols.edits.length ? XlsxPatch.patch(src.bytes, S.sheet, cols.edits, sheetFormulas()) : src.bytes;
    return { ...built, bytes, source: { bytes } };
  }
  if (src) {
    const source = { ...src, text: CsvPatch.patch(src.text, src.sep, cols.edits) };
    return { ...built, bytes: CsvPatch.encode(source), source };
  }
  return { ...built, bytes: rewriteFile(cols), source: null };
}
// Without formatting; for .xls and .ods
function rewriteFile(cols) {
  const wb = structuredClone(S.wb), ext = extOf(S.fileName);
  applyEdits(wb.Sheets[S.sheet], cols);
  return new Uint8Array(XLSX.write(wb, { bookType: BOOK_TYPES[ext] || 'xlsx', type: 'array', bookVBA: ext === 'xlsm' }));
}
// The file was written: its content becomes what is in memory, so nothing is pending any more.
function finishExport({ cols, source, nets, volts, wb, sheet }) {
  if (S.wb !== wb) return;                                   // another file was opened meanwhile
  applyEdits(wb.Sheets[sheet], cols);
  S.source = source;
  if (S.sheet !== sheet) return;
  commitTyped();
  // keep what was changed while the file was being written
  const newer = (now, then) => Object.fromEntries(Object.entries(now).filter(([k, v]) => then[k] !== v));
  S.nets = newer(S.nets, nets); S.volts = newer(S.volts, volts);
  S.rows = sheetRows(S.sheet);
  // (a column in which nothing was written, not even a header, doesn't exist)
  const width = Math.max(0, ...S.rows.map(r => r.length)), col = c => c >= 0 && c - S.origin.c < width ? c - S.origin.c : -1;
  S.map = { ...S.map, net: col(cols.netCol), volt: col(cols.voltCol) };
  refreshMapping(); rebuild(false);
}

function exportName() {
  const m = /^(.*?)(\.[^.]+)?$/.exec(S.fileName);
  return `${m[1] || 'ballout'}_export${m[2] || '.xlsx'}`;
}
async function exportFile() {
  if (!S.wb || !S.balls.length) return;
  try {
    let built;
    try { built = buildFile(); } catch (e) {
      if (!confirm(`The formatting of this file can't be kept (${e.message}). Export without formatting?`)) return;
      const cols = collectEdits();
      built = { cols, nets: { ...S.nets }, volts: { ...S.volts }, wb: S.wb, sheet: S.sheet, bytes: rewriteFile(cols), source: null };
    }
    if (Desktop) { await Desktop.saveCopy(built); return; }
    download(new Blob([built.bytes], { type: 'application/octet-stream' }), exportName());
    finishExport(built);
  } catch (e) { alert('Export failed: ' + (e.message || e)); }
}
$('#export').onclick = exportFile;
function download(blob, name) {
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}

/* ---------------- controls ---------------- */
$('#file').onchange = e => { if (e.target.files[0]) loadFile(e.target.files[0]); e.target.value = ''; };
$('#sheet').onchange = e => { if (confirmDiscard()) selectSheet(e.target.value); else e.target.value = S.sheet; };
// Changes the header row or a column. Nets follow their sheet row and voltages their bank; if a change
// leaves some without a place to go, ask first and undo the change on "Cancel".
function remap(headerRow, map, fit) {
  commitTyped();
  const prev = { headerRow: S.headerRow, map: S.map };
  const bankChanged = map.bank !== S.map.bank;
  const others = ['x', 'y', 'bank', 'net', 'volt'].some(k => map[k] !== S.map[k]) || headerRow !== S.headerRow;
  S.headerRow = headerRow; S.map = map;
  rebuild(fit);
  const rows = new Set(S.balls.map(b => String(b.sheetRow)));
  const lostNets = Object.keys(S.nets).filter(r => !rows.has(r));
  const lostVolts = Object.keys(S.volts).filter(b => bankChanged || !S.bankIdx.has(b));
  const n = lostNets.length + lostVolts.length;
  if (n) {
    if (confirm(`${n} change(s) not saved yet don't fit the new columns or header row. Discard them?`)) {
      for (const r of lostNets) delete S.nets[r];
      for (const b of lostVolts) delete S.volts[b];
    } else { Object.assign(S, prev); rebuild(fit); refreshMapping(); return; }
    rebuild(fit);
  }
  if (others) clearHistory();                                // the steps may not fit the new columns
  refreshMapping();
}
$('#headerRow').onchange = e => {
  // shown as the sheet row number, see refreshMapping()
  remap(Math.max(0, Math.min(S.rows.length, (parseInt(e.target.value) || 0) - S.origin.r)), S.map, true);
};
for (const [k, id] of MAP_IDS) {
  $(id).onchange = e => {
    remap(S.headerRow, { ...S.map, [k]: +e.target.value }, k === 'x' || k === 'y' || (k === 'pin' && S.byName));
    if (k === 'pin' && canUseNames()) askNames();
  };
}
$('#srcConv').onchange = e => {
  const [side, ydir] = e.target.value.split('-');
  S.srcSide = side;
  if (S.yDown !== (ydir === 'down')) { S.yDown = ydir === 'down'; rebuild(true); }
  viewChanged();
};
$('#vTop').onclick = () => { S.dispSide = 'top'; viewChanged(); };
$('#vBottom').onclick = () => { S.dispSide = 'bottom'; viewChanged(); };
$('#rotL').onclick = () => rotate(-90);
$('#rotR').onclick = () => rotate(90);
$('#zoomIn').onclick = () => zoom(1.3);
$('#zoomOut').onclick = () => zoom(1 / 1.3);
$('#fit').onclick = fitView;
function setMode(mode) {
  S.mode = mode;
  $('#mSelect').classList.toggle('on', mode === 'select'); $('#mMove').classList.toggle('on', mode === 'move');
  cv.classList.toggle('move', mode === 'move');
}
$('#mSelect').onclick = () => setMode('select');
$('#mMove').onclick = () => setMode('move');
function setColorMode(mode) {
  S.colorMode = mode;
  $('#cNet').classList.toggle('on', mode === 'net'); $('#cBank').classList.toggle('on', mode === 'bank');
  draw();
}
$('#cNet').onclick = () => setColorMode('net');
$('#cBank').onclick = () => setColorMode('bank');
function rotate(d) { S.rot = (S.rot + d + 360) % 360; viewChanged(); }
function viewChanged() {
  $('#vTop').classList.toggle('on', S.dispSide === 'top');
  $('#vBottom').classList.toggle('on', S.dispSide === 'bottom');
  fitView();
}

$('#find').addEventListener('keydown', e => {
  e.stopPropagation();
  if (e.key === 'Escape') e.target.blur();
  if (e.key === 'Enter') find();
});
$('#findBtn').onclick = find;
// the first match, or the next one if nothing else was typed since
function find() {
  const q = $('#find').value.trim().toUpperCase(); if (!q) return;
  if (q !== S.findQ) {
    S.findQ = q; S.findI = 0;
    // exact pin/name/alt/net matches win; otherwise substring matches on name, alt and net
    const fields = b => [b.name, netOf(b), ...b.alt].map(t => t.toUpperCase());
    const exact = S.balls.filter(b => b.pin.toUpperCase() === q || fields(b).includes(q));
    S.found = exact.length ? exact : S.balls.filter(b => fields(b).some(t => t.includes(q)));
  } else if (S.found.length) {
    S.findI = (S.findI + 1) % S.found.length;
  }
  if (!S.found.length) {
    $('#findMsg').textContent = 'No match';
    draw(); return;
  }
  $('#findMsg').textContent = S.found.length > 1 ? `Match ${S.findI + 1} of ${S.found.length}` : '1 match';
  const b = S.found[S.findI];
  S.scale = Math.max(S.scale, 26 / b.r);
  const [sx, sy] = toScreen(b.x, b.y);
  S.panX += W / 2 - sx; S.panY += H / 2 - sy;
  select([b], false);
}
$('#find').addEventListener('search', e => { if (!e.target.value) clearFind(); });
function clearFind() { S.found = []; S.findQ = ''; $('#findMsg').textContent = ''; draw(); }

document.addEventListener('keydown', e => {
  if (e.target.tagName === 'INPUT' || e.target.tagName === 'SELECT' || e.ctrlKey || e.metaKey || e.altKey) return;
  const k = e.key.toLowerCase();
  if (k === 'r') rotate(e.shiftKey ? -90 : 90);
  else if (k === 'b') { S.dispSide = S.dispSide === 'top' ? 'bottom' : 'top'; viewChanged(); }
  else if (k === 'f') fitView();
  else if (e.key === '/') { e.preventDefault(); $('#find').focus(); $('#find').select(); }
  else if (e.key === 'Escape') { discardTyped(); select([]); $('#find').value = ''; clearFind(); }
});
document.addEventListener('keydown', e => {
  if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
  const k = e.key.toLowerCase(), t = e.target;
  if (k !== 'z' && k !== 'y') return;
  // while something is being typed, undo works on the text
  if (typed.net || t.id === 'find' || (t.dataset?.b != null && t.value !== voltOf(t.dataset.b))) return;
  e.preventDefault();
  k === 'y' || e.shiftKey ? redo() : undo();
});

// drag & drop anywhere
let dragDepth = 0;
window.addEventListener('dragenter', e => { e.preventDefault(); dragDepth++; document.body.classList.add('drop'); });
window.addEventListener('dragleave', () => { if (--dragDepth <= 0) { dragDepth = 0; document.body.classList.remove('drop'); } });
window.addEventListener('dragover', e => e.preventDefault());
window.addEventListener('drop', e => {
  e.preventDefault(); dragDepth = 0; document.body.classList.remove('drop');
  const f = e.dataTransfer.files[0]; if (f) loadFile(f);
});

window.addEventListener('resize', resize);

/* ---------------- demo packages: used by the tests, not offered in the page ---------------- */
function loadDemo(which = 'bga') {
  // demo_<which>.csv is inlined by 'make'; unbuilt, src/index.html fetches it (works over http only)
  const el = $('#demo-' + which);
  const open = text => {
    const { wb, source } = parseText({ text, enc: 'utf-8', bom: false });
    openWorkbook(wb, `demo_${which}.csv`, false, { source });
  };
  if (el.textContent.trim()) { open(el.textContent.replace(/^\n/, '')); return; }
  fetch(el.dataset.src).then(r => { if (!r.ok) throw new Error(r.status); return r.text(); }).then(open)
    .catch(() => showError('Demo data not embedded: run make and open dist/bga_viewer.html.'));
}

function esc(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]); }

function showError(msg) {
  const el = $('#empty');
  el.style.display = 'flex';
  el.innerHTML = `<div class="warn">${esc(msg)}</div>`;
}
window.addEventListener('error', e => { if (!S.balls.length) showError(e.message); });

setMode('select'); setColorMode(S.colorMode); updateHistory(); renderSel();
viewChanged();
resize();
if (typeof XLSX === 'undefined') {
  showError('Spreadsheet library not loaded: run make and open dist/bga_viewer.html.');
}
