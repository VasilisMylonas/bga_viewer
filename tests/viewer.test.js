'use strict';
// Drives the built single-file viewer in Chromium. Run with `make test`.
const { test, before, after, beforeEach, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { chromium } = require('playwright');

const HTML = path.resolve(process.env.VIEWER_HTML || path.join(__dirname, '../dist/bga_viewer.html'));
let browser, page, dialogs, errors, acceptDialogs;

before(async () => { browser = await chromium.launch(); });
after(async () => { await browser?.close(); });
beforeEach(async () => {
  dialogs = []; errors = []; acceptDialogs = true;
  page = await browser.newPage({ viewport: { width: 1300, height: 800 } });
  page.setDefaultTimeout(5000);
  page.on('dialog', d => { dialogs.push(d.message()); return acceptDialogs ? d.accept() : d.dismiss(); });
  page.on('pageerror', e => errors.push(e.message));
  await page.goto(pathToFileURL(HTML).href);
});
afterEach(async () => { await page.close(); assert.deepEqual(errors, []); });

async function open(name, content) {
  await page.setInputFiles('#file', { name, mimeType: 'application/octet-stream', buffer: Buffer.from(content) });
  await page.waitForFunction(n => S.fileName === n, name);
}
async function exportFile() {
  const [d] = await Promise.all([page.waitForEvent('download'), page.click('#export')]);
  return fs.readFileSync(await d.path());
}
const exportText = async () => (await exportFile()).toString('utf8').trimEnd().split('\n');
async function clickBall(i) {
  const [x, y] = await page.evaluate(i => {
    const r = cv.getBoundingClientRect(), [sx, sy] = toScreen(S.balls[i].x, S.balls[i].y);
    return [r.x + sx, r.y + sy];
  }, i);
  await page.mouse.click(x, y);
  await page.waitForFunction(i => S.popBall === S.balls[i] && document.activeElement.id === 'popNet', i);
}
async function setNet(i, net) { await clickBall(i); await page.fill('#popNet', net); await page.keyboard.press('Enter'); await page.click('#popClose'); }
const bankInput = b => page.locator(`#banks input[data-b="${b}"]`);
const text = sel => page.textContent(sel);

const CSV = 'Pin,X,Y,Bank,Name\nA1,0,2,1,foo\nA2,1,2,1,bar\nB1,0,1,2,baz\nB2,1,1,2,qux\nC1,0,0,2,c1\nC2,1,0,2,c2\n';

test('demos load', async () => {
  const want = { bga: 306, vbga: 409, irregular: 263, staggered: 144, rect: 240, sip: 126, wlcsp: 19, large: 2376, messy: 10 };
  for (const [id, n] of Object.entries(want)) {
    await page.evaluate(id => loadDemo(id), id);
    assert.equal(await page.evaluate(() => S.balls.length), n, id);
  }
  assert.match(await text('#srcMsg'), /1 pair\(s\) of balls at the same position: 6\/6b/);
});

test('CSV: set net and voltage, export, reopen', async () => {
  await open('a.csv', CSV);
  await setNet(0, 'CLK');
  await bankInput('2').fill('1.8'); await page.keyboard.press('Enter');
  assert.match(await text('#fname'), /2 changes not exported/);
  const out = await exportText();
  assert.deepEqual(out.slice(0, 4),
    ['Pin,X,Y,Bank,Name,Net,Voltage', 'A1,0,2,1,foo,CLK,', 'A2,1,2,1,bar,,', 'B1,0,1,2,baz,,1.8']);
  assert.equal(await text('#fname'), 'a.csv');
  await open('b.csv', out.join('\n'));
  assert.deepEqual(await page.evaluate(() => [netOf(S.balls[0]), voltOf('1'), voltOf('2')]), ['CLK', '', '1.8']);
});

test('XLSX: edits survive export, other sheets are kept, table may start below row 1', async () => {
  const bytes = await page.evaluate(() => {
    const wb = XLSX.utils.book_new(), ws = XLSX.utils.aoa_to_sheet([]);
    XLSX.utils.sheet_add_aoa(ws, [['Pin', 'X', 'Y', 'Bank'], ['A1', 0, 0, 1], ['A2', 1, 0, 1]], { origin: 'B3' });
    ws['!ref'] = 'B3:E5';
    XLSX.utils.book_append_sheet(wb, ws, 'Balls');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['keep me']]), 'Other');
    return [...new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }))];
  });
  await open('a.xlsx', Buffer.from(bytes));
  assert.equal(await page.inputValue('#headerRow'), '3');
  // the header row is entered as the sheet row number
  await page.fill('#headerRow', '4'); await page.keyboard.press('Tab');
  assert.equal(await page.evaluate(() => S.balls.length), 1);
  await page.fill('#headerRow', '3'); await page.keyboard.press('Tab');
  assert.equal(await page.evaluate(() => S.balls.length), 2);
  await setNet(1, 'N1');
  const out = await exportFile();
  const got = await page.evaluate(b => {
    const wb = XLSX.read(new Uint8Array(b), { type: 'array' });
    return [wb.SheetNames, wb.Sheets.Balls.F3.v, wb.Sheets.Balls.F5.v, wb.Sheets.Other.A1.v];
  }, [...out]);
  assert.deepEqual(got, [['Balls', 'Other'], 'Net', 'N1', 'keep me']);
});

// zip entries, read independently of the app
function unzip(buf) {
  const zlib = require('node:zlib'), out = {};
  let p = buf.readUInt32LE(buf.length - 6);
  while (buf.readUInt32LE(p) === 0x02014B50) {
    const nl = buf.readUInt16LE(p + 28), size = buf.readUInt32LE(p + 20), at = buf.readUInt32LE(p + 42);
    const start = at + 30 + buf.readUInt16LE(at + 26) + buf.readUInt16LE(at + 28), data = buf.subarray(start, start + size);
    const raw = buf.readUInt16LE(p + 10) ? zlib.inflateRawSync(data) : data;
    assert.equal(zlib.crc32(raw), buf.readUInt32LE(p + 16));
    out[buf.toString('utf8', p + 46, p + 46 + nl)] = raw.toString('latin1');
    p += 46 + nl + buf.readUInt16LE(p + 30) + buf.readUInt16LE(p + 32);
  }
  return out;
}
const cellXml = (xml, a) => new RegExp(`<c r="${a}"[^>]*?(/>|>.*?</c>)`).exec(xml)?.[0];
const styleOf = c => / s="(\d+)"/.exec(c)?.[1];

test('XLSX: only the edited cells change, formatting stays', async () => {
  const src = fs.readFileSync(path.join(__dirname, 'fixtures/formatted.xlsx'));
  await open('formatted.xlsx', src);
  await setNet(0, 'A<&> net');
  await setNet(1, '');
  await bankInput('2').fill('3.3'); await page.keyboard.press('Enter');
  const out = await exportFile(), a = unzip(src), b = unzip(out), SHEET = 'xl/worksheets/sheet1.xml';
  assert.deepEqual(Object.keys(b), Object.keys(a));
  assert.deepEqual(Object.keys(a).filter(k => a[k] !== b[k]).sort(), ['xl/workbook.xml', SHEET]);
  assert.match(b['xl/workbook.xml'], /fullCalcOnLoad="1"/);
  const edited = ['E4', 'E5', 'F7', 'F8', 'F9'];
  for (const c of edited) assert.equal(styleOf(cellXml(b[SHEET], c)), styleOf(cellXml(a[SHEET], c)), c);
  assert.match(cellXml(b[SHEET], 'E4'), /A&lt;&amp;&gt; net/);
  assert.doesNotMatch(cellXml(b[SHEET], 'E5'), /<v>|<is>/);
  assert.match(cellXml(b[SHEET], 'F7'), /<v>3.3<\/v>/);
  const rest = x => edited.reduce((t, c) => t.replace(cellXml(t, c), c), x.replace(/^<\?xml.*?\?>\s*/, '').replace(/\s*\/>/g, '/>')
    .replace(/<([\w:]+)([^<>]*)><\/\1>/g, '<$1$2/>'));      // <v></v> and <v/> are the same
  assert.equal(rest(b[SHEET]), rest(a[SHEET]));

  // a second export builds on the first; exporting without changes gives the same file
  await setNet(2, 'N2');
  const again = unzip(await exportFile())[SHEET];
  assert.match(cellXml(again, 'E4'), /A&lt;&amp;&gt; net/);
  assert.match(cellXml(again, 'E6'), /N2/);
  await open('same.xlsx', src);
  assert.ok((await exportFile()).equals(src));
});

test('XLSX: new columns take the formatting of the last one', async () => {
  await open('formatted.xlsx', fs.readFileSync(path.join(__dirname, 'fixtures/formatted.xlsx')));
  await page.selectOption('#mapNet', '-1');
  await setNet(0, 'N1');
  const xml = unzip(await exportFile())['xl/worksheets/sheet1.xml'];
  for (const r of [3, 4]) assert.equal(styleOf(cellXml(xml, 'I' + r)), styleOf(cellXml(xml, 'H' + r)));
  assert.match(xml, /<dimension ref="A1:I9"/);
});

test('XLSX: overwriting a shared formula keeps the others and drops the calculation chain', async () => {
  const got = await page.evaluate(() => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['x']]), 'S');
    const z = XLSX.CFB.read(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })), { type: 'array' });
    const enc = s => new TextEncoder().encode(s), dec = p => new TextDecoder().decode(Uint8Array.from(XLSX.CFB.find(z, p).content));
    const set = (p, s) => { XLSX.CFB.utils.cfb_del(z, p); XLSX.CFB.utils.cfb_add(z, p, enc(s)); };
    set('/xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
      '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c></row>' +
      '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c></row>' +
      '<row r="3"><c><v>3</v></c><c><f t="shared" si="0"/><v>6</v></c></row></sheetData></worksheet>');
    set('/xl/calcChain.xml', '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B1" i="1"/></calcChain>');
    set('/xl/_rels/workbook.xml.rels', dec('/xl/_rels/workbook.xml.rels').replace('</Relationships>',
      '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>'));
    set('/[Content_Types].xml', dec('/[Content_Types].xml').replace('</Types>',
      '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>'));
    const bytes = Uint8Array.from(XLSX.CFB.write(z, { type: 'array', fileType: 'zip' }));
    openWorkbook(XLSX.read(bytes, { type: 'array' }), 's.xlsx', true, bytes);
    return [...XlsxPatch.patch(bytes, 'S', [{ r: 0, c: 1, v: 'N1', like: -1 }], sheetFormulas())];
  });
  const z = unzip(Buffer.from(got)), xml = z['xl/worksheets/sheet1.xml'];
  assert.match(xml, /<f>A2\*2<\/f>.*<f>A3\*2<\/f>/);
  assert.doesNotMatch(xml, /shared/);
  assert.equal(z['xl/calcChain.xml'], undefined);
  assert.doesNotMatch(z['[Content_Types].xml'] + z['xl/_rels/workbook.xml.rels'], /calcChain/);
});

test('voltages that are already right keep their notation', async () => {
  await open('a.csv', 'Pin,X,Y,Bank,Voltage\nA1,0,0,1,1.80\nA2,1,0,1,1.8V\nA3,0,1,2,\nA4,1,1,2,\n');
  await setNet(0, 'N1');
  assert.deepEqual((await exportText()).slice(1, 3), ['A1,0,0,1,1.80,N1', 'A2,1,0,1,1.8V,']);
});

test('CSV: only the edited fields change', async () => {
  const src = 'sep=;\r\n"Pin";X (\xb5m);Y;Bank;Net;Note;Voltage\r\nA1; 0,50;0;"1";OLD;"a ""q""; b";1.80\r\n\r\n"A2";1,50;0;01;;"two\r\nlines";\r\nshort;9\r\n';
  await open('a.csv', Buffer.from(src, 'latin1'));
  await page.evaluate(() => { setNet(S.balls[0], 'N;1'); setNet(S.balls[1], 'N"2'); });
  const want = src.replace('OLD', '"N;1"').replace('01;;', '01;"N""2";');
  assert.equal((await exportFile()).toString('latin1'), want);
  // a character the old encoding doesn't have: the file becomes UTF-8, with a byte order mark
  await page.evaluate(() => setNet(S.balls[0], 'Ω'));
  assert.equal((await exportFile()).toString('utf8'), '\uFEFF' + want.replace('"N;1"', 'Ω'));
});

test('CSV: UTF-16 and byte order marks are kept', async () => {
  for (const [bom, enc] of [['\xff\xfe', 'utf16le'], ['\xef\xbb\xbf', 'utf8']]) {
    const file = t => Buffer.concat([Buffer.from(bom, 'latin1'), Buffer.from(t, enc)]);
    await open(enc + '.txt', file('Pin\tX\tY\tNet\tVoltage\nΩ1\t0\t0\t\t\nΩ2\t1\t0\t\t'));
    await page.evaluate(() => setNet(S.balls[1], 'N€'));
    assert.deepEqual(await exportFile(), file('Pin\tX\tY\tNet\tVoltage\nΩ1\t0\t0\t\t\nΩ2\t1\t0\tN€\t'));
  }
});

test('XLS and ODS export', async () => {
  for (const [ext, bookType] of [['xls', 'biff8'], ['ods', 'ods']]) {
    const bytes = await page.evaluate(t => [...new Uint8Array(XLSX.write(XLSX.read('Pin,X,Y,Bank\nA1,0,0,1\nA2,1,0,1', { type: 'string' }), { type: 'array', bookType: t }))], bookType);
    await open('a.' + ext, Buffer.from(bytes));
    await page.evaluate(() => setNet(S.balls[1], 'N1'));
    const out = await exportFile();
    await open('b.' + ext, out);
    assert.deepEqual(await page.evaluate(() => S.balls.map(netOf)), ['', 'N1'], ext);
  }
});

test('nets stay on their row when the Pin column changes', async () => {
  await open('a.csv', CSV);
  await setNet(0, 'N1');
  await page.selectOption('#mapPin', { label: 'E · Name' });
  assert.deepEqual(dialogs, []);
  assert.equal((await exportText())[1], 'A1,0,2,1,foo,N1,');
});

test('changing the Bank column asks before dropping voltages', async () => {
  await open('a.csv', CSV);
  await bankInput('1').fill('1.8'); await page.keyboard.press('Enter');
  acceptDialogs = false;
  await page.selectOption('#mapBank', { label: 'E · Name' });
  assert.equal(dialogs.length, 1);
  assert.equal(await page.inputValue('#mapBank'), '3');
  assert.equal(await bankInput('1').inputValue(), '1.8');
  acceptDialogs = true;
  await page.selectOption('#mapBank', { label: 'E · Name' });
  assert.equal(await text('#fname'), 'a.csv');
});

test('a header row change asks before dropping the net of a row it hides', async () => {
  await open('a.csv', CSV);
  await setNet(0, 'N1');
  acceptDialogs = false;
  await page.fill('#headerRow', '2'); await page.keyboard.press('Tab');
  assert.equal(dialogs.length, 1);
  assert.equal(await page.inputValue('#headerRow'), '1');
  assert.equal((await exportText())[1], 'A1,0,2,1,foo,N1,');
});

test('balls with the same pin name have separate nets', async () => {
  await open('a.csv', 'Pin,X,Y,Bank\nGND,0,0,1\nGND,1,0,1\nA3,0,1,1\nA4,1,1,1\n');
  await setNet(0, 'N1');
  assert.deepEqual((await exportText()).slice(1, 3), ['GND,0,0,1,N1,', 'GND,1,0,1,,']);
});

test('a typed net is saved on leaving the popover, and discarded by Escape', async () => {
  await page.evaluate(() => loadDemo('bga'));
  const last = await page.evaluate(() => S.balls.length - 1);
  await clickBall(0); await page.keyboard.type('CLK');
  await clickBall(last);
  assert.equal(await page.inputValue('#popNet'), '');
  await page.keyboard.type('RST'); await page.click('#popClose');
  await clickBall(last - 1); await page.keyboard.type('NO'); await page.keyboard.press('Escape');
  await clickBall(last - 2); await page.keyboard.type('EXP');
  assert.deepEqual(await page.evaluate(() => { commitNet(); return S.balls.map(netOf).filter(Boolean); }), ['CLK', 'EXP', 'RST']);
});

test('a typed net is included when exporting straight away', async () => {
  await open('a.csv', CSV);
  await clickBall(0); await page.keyboard.type('CLK');
  assert.equal((await exportText())[1], 'A1,0,2,1,foo,CLK,');
});

test('text files keep their separator', async () => {
  const rows = [['Pin', 'X', 'Y', 'Bank', 'Alt'], ['A1', '0,5', '0,5', '1', 'a, b, c'], ['A2', '1,5', '0,5', '1', 'd, e']];
  for (const [name, sep] of [['a.csv', ';'], ['b.csv', '\t'], ['c.tsv', '\t'], ['d.txt', '|'], ['e.txt', ';']]) {
    await open(name, rows.map(r => r.join(sep)).join('\r\n'));
    assert.deepEqual(await page.evaluate(() => S.balls.map(b => [b.x, b.y, b.alt.length])), [[0.5, 0.5, 3], [1.5, 0.5, 2]], name);
    const want = rows.map((r, i) => [...r, ...(i ? ['', ''] : ['Net', 'Voltage'])].join(sep)).join('\r\n');
    assert.equal((await exportFile()).toString(), want, name);
  }
  await open('f.csv', 'Pin,X,Y,Bank,Alt\nA1,0,0,1,"a;b;c"\nA2,1,0,1,d;e\n');
  assert.equal((await exportText())[0], 'Pin,X,Y,Bank,Alt,Net,Voltage');
});

test('a first file without X/Y columns asks for them', async () => {
  await open('a.csv', 'Pin,Bank,Name\nA1,1,foo\nA2,1,bar\n');
  await page.waitForFunction(() => document.querySelector('#srcMsg').textContent);
  assert.deepEqual(dialogs, []);
  assert.equal(await text('#srcMsg'), 'Select the X and Y columns.');
});

test('Tab moves through the bank voltages', async () => {
  await open('a.csv', CSV);
  await bankInput('1').click();
  await page.keyboard.type('1.80V'); await page.keyboard.press('Tab');
  await page.keyboard.type('3.3'); await page.keyboard.press('Tab');
  assert.deepEqual(await page.evaluate(() => S.volts), { 1: '1.8', 2: '3.3' });
  assert.equal(await bankInput('1').inputValue(), '1.8');
});

test('row letters get distinct, ordered positions', async () => {
  const load = async letters => {
    await open(`${letters.length}.csv`, 'Pin,X,Y,Bank\n' + letters.map(l => `${l}1,1,${l},1`).join('\n'));
    return page.evaluate(() => S.balls.map(b => -b.y));
  };
  const all = [...'ABCDEFGHIJKLMNOPQRSTUVWXYZ'];
  assert.deepEqual(await load([...all, 'AA']), [...all, 'AA'].map((_, i) => i + 1));
  const jedec = [...'ABCDEFGHJKLMNPRTUVWY', 'AA', 'AB'];     // no gaps for the skipped letters
  assert.deepEqual(await load(jedec), jedec.map((_, i) => i + 1));
});
