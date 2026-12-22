"use strict";
/* Changes single fields of a CSV/TSV text and leaves the rest as it is: quoting, line endings, encoding,
   a "sep=" line. Splits lines and fields the same way as SheetJS, so row and column numbers agree. */
const CsvPatch = (() => {
  const CP1252 = new Map(Array.from(new TextDecoder('windows-1252').decode(Uint8Array.from({ length: 256 }, (_, i) => i)), (ch, i) => [ch, i]));

  // -> { text, enc, bom }; text is without the byte order mark
  function decode(bytes) {
    if (bytes[0] === 0xFF && bytes[1] === 0xFE) return { text: new TextDecoder('utf-16le').decode(bytes), enc: 'utf-16le', bom: true };
    const bom = bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF;
    try { return { text: new TextDecoder('utf-8', { fatal: true }).decode(bytes), enc: 'utf-8', bom }; } catch {
      return { text: new TextDecoder('windows-1252').decode(bytes), enc: 'windows-1252', bom: false };
    }
  }
  function encode({ text, enc, bom }) {
    if (enc === 'utf-16le') {
      const out = new Uint8Array(2 + text.length * 2), v = new DataView(out.buffer);
      v.setUint16(0, 0xFEFF, true);
      for (let i = 0; i < text.length; i++) v.setUint16(2 + i * 2, text.charCodeAt(i), true);
      return out;
    }
    if (enc === 'windows-1252') {
      const codes = Array.from(text, ch => CP1252.get(ch));
      if (!codes.includes(undefined)) return Uint8Array.from(codes);
      bom = true;                                            // a new net has other characters: becomes UTF-8
    }
    return new TextEncoder().encode((bom ? '\uFEFF' : '') + text);
  }

  function split(text, sep) {
    const records = [];
    let i = 0;
    while (i < text.length) {
      const fields = [];
      let eol = '';
      for (;;) {
        const start = i, quotable = text[i] === '"';
        let quoted = false;
        for (; i < text.length; i++) {
          const ch = text[i];
          if (ch === '"' && quotable) quoted = !quoted;
          else if (!quoted && (ch === sep || ch === '\n' || ch === '\r')) break;
        }
        fields.push(text.slice(start, i));
        if (text[i] === sep) { i++; continue; }
        if (i < text.length) { eol = text[i] === '\r' && text[i + 1] === '\n' ? '\r\n' : text[i]; i += eol.length; }
        break;
      }
      records.push({ fields, eol });
    }
    return records;
  }

  // edits: [{ r, c, v }], 0-based
  function patch(text, sep, edits) {
    const head = /^sep=.(\r\n|\r|\n)/.exec(text)?.[0] || '';
    const records = split(text.slice(head.length), sep);
    const width = Math.max(0, ...records.map(r => r.fields.length));
    const newWidth = Math.max(width, ...edits.map(e => e.c + 1));
    const quote = v => /["\r\n]/.test(v) || v.includes(sep) ? `"${v.replace(/"/g, '""')}"` : v;
    if (newWidth > width) for (const { fields } of records) if (fields.length === width) while (fields.length < newWidth) fields.push('');
    for (const { r, c, v } of edits) {
      const { fields } = records[r];
      while (fields.length <= c) fields.push('');
      fields[c] = quote(String(v));
    }
    return head + records.map(r => r.fields.join(sep) + r.eol).join('');
  }
  return { decode, encode, patch };
})();
