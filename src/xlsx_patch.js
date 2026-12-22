"use strict";
/* Changes single cells inside an .xlsx/.xlsm file. SheetJS can't write formatting, so instead of writing the
   workbook anew, only the XML of the edited cells is changed; every other part of the file (styles, charts,
   images, macros, other sheets) is copied over byte for byte. */
const XlsxPatch = (() => {
  const { _inflateRaw, _deflateRaw } = XLSX.CFB.utils;
  const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

  /* ---- zip ---- */
  const CRC = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xEDB88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
  function crc32(b) { let c = ~0; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 255] ^ (c >>> 8); return ~c >>> 0; }
  const view = b => new DataView(b.buffer, b.byteOffset, b.byteLength);
  const isZip = b => b.length > 22 && b[0] === 0x50 && b[1] === 0x4B && b[2] === 3 && b[3] === 4;

  function unzip(bytes) {
    const v = view(bytes);
    let e = bytes.length - 22;
    while (e >= 0 && v.getUint32(e, true) !== 0x06054B50) e--;
    if (e < 0) throw new Error('not a complete zip file');
    const n = v.getUint16(e + 10, true), files = [];
    let p = v.getUint32(e + 16, true);
    if (n === 0xFFFF || p === 0xFFFFFFFF) throw new Error('zip64 is not supported');
    for (let i = 0; i < n; i++) {
      if (v.getUint32(p, true) !== 0x02014B50) throw new Error('damaged zip directory');
      const nl = v.getUint16(p + 28, true), xl = v.getUint16(p + 30, true), cl = v.getUint16(p + 32, true);
      const size = v.getUint32(p + 20, true), at = v.getUint32(p + 42, true);
      const start = at + 30 + v.getUint16(at + 26, true) + v.getUint16(at + 28, true);
      files.push({
        name: new TextDecoder().decode(bytes.subarray(p + 46, p + 46 + nl)),
        head: bytes.slice(p, p + 46 + nl + xl + cl), data: bytes.subarray(start, start + size),
      });
      p += 46 + nl + xl + cl;
    }
    return files;
  }
  function readPart(f) {
    const v = view(f.head), method = v.getUint16(10, true), size = v.getUint32(24, true);
    if (v.getUint16(8, true) & 1) throw new Error('the file is encrypted');
    if (method !== 0 && method !== 8) throw new Error('unknown zip compression');
    const raw = method === 0 ? f.data : Uint8Array.from(_inflateRaw(f.data, size)).subarray(0, size);
    if (crc32(raw) !== v.getUint32(16, true)) throw new Error(`${f.name} is damaged`);
    return new TextDecoder().decode(raw);
  }
  function writePart(f, text) {
    const raw = new TextEncoder().encode(text), v = view(f.head);
    f.data = Uint8Array.from(_deflateRaw(raw));
    v.setUint16(10, 8, true); v.setUint32(16, crc32(raw), true);
    v.setUint32(20, f.data.length, true); v.setUint32(24, raw.length, true);
  }
  function zip(files) {
    const out = [], dir = [];
    let at = 0, dirSize = 0;
    for (const f of files) {
      const h = view(f.head), nl = h.getUint16(28, true);
      h.setUint16(8, h.getUint16(8, true) & ~8, true);      // sizes are in the header, no data descriptor
      h.setUint32(42, at, true);
      const local = new Uint8Array(30 + nl);
      view(local).setUint32(0, 0x04034B50, true);
      local.set(f.head.subarray(6, 30), 4);                 // version … name length: same layout in both headers
      local.set(f.head.subarray(46, 46 + nl), 30);          // extra field length (offset 28) stays 0
      view(local).setUint16(28, 0, true);
      out.push(local, f.data); at += local.length + f.data.length;
      dir.push(f.head); dirSize += f.head.length;
    }
    const end = new Uint8Array(22), v = view(end);
    v.setUint32(0, 0x06054B50, true); v.setUint16(8, files.length, true); v.setUint16(10, files.length, true);
    v.setUint32(12, dirSize, true); v.setUint32(16, at, true);
    const res = new Uint8Array(at + dirSize + 22);
    let p = 0; for (const b of [...out, ...dir, end]) { res.set(b, p); p += b.length; }
    return res;
  }

  /* ---- xml ---- */
  function parseXml(text) {
    const doc = new DOMParser().parseFromString(text, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('invalid XML in the workbook');
    return doc;
  }
  const toXml = doc => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + new XMLSerializer().serializeToString(doc.documentElement);
  const kids = (el, name) => el ? [...el.children].filter(c => c.localName === name) : [];
  function make(parent, name) {
    const root = parent.ownerDocument.documentElement;
    return parent.ownerDocument.createElementNS(root.namespaceURI, root.prefix ? `${root.prefix}:${name}` : name);
  }
  // resolves a relationship target against the folder of the part that has it
  function resolve(base, target) {
    const parts = target.startsWith('/') ? [] : base.split('/').slice(0, -1);
    for (const s of target.split('/')) { if (s === '..') parts.pop(); else if (s && s !== '.') parts.push(s); }
    return parts.join('/');
  }
  const relsOf = part => part.replace(/([^/]*)$/, '_rels/$1.rels');

  /* ---- workbook ---- */
  // edits: [{ r, c, v, like }]: 0-based cell, value ('' clears it, keeping its formatting), and for a new
  // cell the column whose formatting it takes. formulas: cell address -> formula, for shared formulas.
  function patch(bytes, sheetName, edits, formulas) {
    const files = unzip(bytes);
    const part = name => {
      const f = files.find(f => f.name.toLowerCase() === name.toLowerCase());
      if (!f) throw new Error(`${name} is missing in the file`);
      return f;
    };
    const rels = parseXml(readPart(part('_rels/.rels')));
    const main = [...rels.getElementsByTagNameNS(REL_NS, 'Relationship')].find(r => /\/officeDocument$/.test(r.getAttribute('Type')));
    if (!main) throw new Error('no workbook in the file');
    const wbName = resolve('', main.getAttribute('Target'));
    const wbDoc = parseXml(readPart(part(wbName))), wbRels = parseXml(readPart(part(relsOf(wbName))));
    const wbRelList = [...wbRels.getElementsByTagNameNS(REL_NS, 'Relationship')];
    const sheet = kids(kids(wbDoc.documentElement, 'sheets')[0], 'sheet').find(s => s.getAttribute('name') === sheetName);
    const rid = sheet && [...sheet.attributes].find(a => a.localName === 'id' && a.namespaceURI)?.value;
    const rel = wbRelList.find(r => r.getAttribute('Id') === rid);
    if (!rel) throw new Error(`sheet ${sheetName} not found`);

    const sheetFile = part(resolve(wbName, rel.getAttribute('Target')));
    const doc = parseXml(readPart(sheetFile));
    const { removedFormula, hasFormula } = patchSheet(doc, edits, formulas);
    writePart(sheetFile, toXml(doc));

    // the calculation chain lists every formula cell; Excel rebuilds it when it is missing
    if (removedFormula) {
      const chain = wbRelList.find(r => /\/calcChain$/.test(r.getAttribute('Type')));
      if (chain) {
        const name = resolve(wbName, chain.getAttribute('Target'));
        chain.remove(); writePart(part(relsOf(wbName)), toXml(wbRels));
        const types = parseXml(readPart(part('[Content_Types].xml')));
        [...types.documentElement.children].find(t => t.getAttribute('PartName')?.toLowerCase() === '/' + name.toLowerCase())?.remove();
        writePart(part('[Content_Types].xml'), toXml(types));
        const i = files.findIndex(f => f.name.toLowerCase() === name.toLowerCase());
        if (i >= 0) files.splice(i, 1);
      }
    }
    // formulas may depend on the edited cells: have them recalculated on opening
    if (hasFormula || Object.keys(formulas).length) {
      const root = wbDoc.documentElement;
      let calc = kids(root, 'calcPr')[0];
      if (!calc) {
        const after = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing',
          'fileRecoveryPr', 'webPublishObjects', 'extLst'];
        calc = make(root, 'calcPr');
        root.insertBefore(calc, [...root.children].find(c => after.includes(c.localName)) || null);
      }
      calc.setAttribute('fullCalcOnLoad', '1');
      writePart(part(wbName), toXml(wbDoc));
    }
    return zip(files);
  }

  function patchSheet(doc, edits, formulas) {
    const { encode_cell, decode_cell, decode_range, encode_range } = XLSX.utils;
    const root = doc.documentElement, data = kids(root, 'sheetData')[0];
    if (!data) throw new Error('the sheet has no cells');
    // row and cell addresses are optional in the file: without one, it follows the previous row or cell
    const rows = new Map();
    let r = -1;
    for (const el of kids(data, 'row')) { r = el.hasAttribute('r') ? +el.getAttribute('r') - 1 : r + 1; rows.set(r, { el, cells: null }); }
    const cellsOf = row => {
      if (row.cells) return row.cells;
      row.cells = new Map();
      let c = -1;
      for (const el of kids(row.el, 'c')) { c = el.hasAttribute('r') ? decode_cell(el.getAttribute('r')).c : c + 1; row.cells.set(c, el); }
      return row.cells;
    };
    const insertSorted = (parent, map, key, el) => {
      let next = null, best = Infinity;
      for (const [k, x] of map) if (k > key && k < best) { best = k; next = x.el || x; }
      // no later one: put it right after the last, before any extension element
      if (!next) { const last = map.size ? map.get(Math.max(...map.keys())) : null; next = last ? (last.el || last).nextSibling : parent.firstChild; }
      parent.insertBefore(el, next);
    };
    let removedFormula = false;
    const lostShared = new Set();
    for (const { r, c, v, like } of edits) {
      let row = rows.get(r);
      if (!row) {
        if (v === '') continue;
        const el = make(data, 'row'); el.setAttribute('r', r + 1);
        insertSorted(data, rows, r, el); row = { el, cells: new Map() }; rows.set(r, row);
      }
      const cells = cellsOf(row);
      let cell = cells.get(c);
      if (!cell) {
        if (v === '') continue;
        cell = make(row.el, 'c'); cell.setAttribute('r', encode_cell({ r, c }));
        const style = cells.get(like)?.getAttribute('s');
        if (style) cell.setAttribute('s', style);
        insertSorted(row.el, cells, c, cell); cells.set(c, cell);
        row.el.removeAttribute('spans');                    // optional hint, would now be too narrow
      }
      cell.setAttribute('r', encode_cell({ r, c }));
      const f = kids(cell, 'f')[0];
      if (f) { removedFormula = true; if (f.getAttribute('t') === 'shared' && f.hasAttribute('ref')) lostShared.add(f.getAttribute('si')); }
      cell.replaceChildren();
      for (const a of ['t', 'cm', 'vm']) cell.removeAttribute(a);
      if (typeof v === 'number') cell.appendChild(make(cell, 'v')).textContent = v;
      else if (v !== '') {
        cell.setAttribute('t', 'inlineStr');
        const t = cell.appendChild(make(cell, 'is')).appendChild(make(cell, 't'));
        t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
        t.textContent = v;
      }
    }
    const hasFormula = doc.getElementsByTagNameNS(root.namespaceURI, 'f').length > 0;
    // cells that shared the formula of an overwritten cell get their own copy
    if (lostShared.size) for (const row of rows.values()) for (const [c, el] of cellsOf(row)) {
      const f = kids(el, 'f')[0];
      if (!f || f.getAttribute('t') !== 'shared' || !lostShared.has(f.getAttribute('si'))) continue;
      const text = formulas[el.getAttribute('r') || encode_cell({ r: +row.el.getAttribute('r') - 1, c })];
      if (!text) throw new Error('a shared formula could not be read');
      f.removeAttribute('t'); f.removeAttribute('si'); f.textContent = text;
    }
    const dim = kids(root, 'dimension')[0];
    if (dim) {
      const range = decode_range(dim.getAttribute('ref'));
      for (const { r, c, v } of edits) if (v !== '') {
        range.s.r = Math.min(range.s.r, r); range.e.r = Math.max(range.e.r, r);
        range.s.c = Math.min(range.s.c, c); range.e.c = Math.max(range.e.c, c);
      }
      dim.setAttribute('ref', encode_range(range));
    }
    return { removedFormula, hasFormula };
  }
  return { patch, isZip };
})();
