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
  await page.waitForFunction(i => S.sel.length === 1 && S.sel[0] === S.balls[i] && document.activeElement.id === 'netInput', i);
}
async function setNet(i, net) { await clickBall(i); await page.fill('#netInput', net); await page.keyboard.press('Enter'); }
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
  assert.match(await text('#changes'), /2 changes not exported/);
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
  assert.equal((await exportText())[1], 'A1,0,2,1,foo,N1');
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
  assert.equal((await exportText())[1], 'A1,0,2,1,foo,N1');
});

test('balls with the same pin name have separate nets', async () => {
  await open('a.csv', 'Pin,X,Y,Bank\nGND,0,0,1\nGND,1,0,1\nA3,0,1,1\nA4,1,1,1\n');
  await setNet(0, 'N1');
  assert.deepEqual((await exportText()).slice(1, 3), ['GND,0,0,1,N1', 'GND,1,0,1,']);
});

test('a typed net is saved on going on to another ball, and discarded by Escape', async () => {
  await page.evaluate(() => loadDemo('bga'));
  const last = await page.evaluate(() => S.balls.length - 1);
  await clickBall(0); await page.keyboard.type('CLK');
  await clickBall(last);
  assert.equal(await page.inputValue('#netInput'), '');
  await page.keyboard.type('RST'); await page.click('#selNone');
  await clickBall(last - 1); await page.keyboard.type('NO'); await page.keyboard.press('Escape');
  await clickBall(last - 2); await page.keyboard.type('EXP');
  assert.deepEqual(await page.evaluate(() => { commitTyped(); return S.balls.map(netOf).filter(Boolean); }), ['CLK', 'EXP', 'RST']);
});

test('a typed net is included when exporting straight away', async () => {
  await open('a.csv', CSV);
  await clickBall(0); await page.keyboard.type('CLK');
  assert.equal((await exportText())[1], 'A1,0,2,1,foo,CLK');
});

test('text files keep their separator', async () => {
  const rows = [['Pin', 'X', 'Y', 'Bank', 'Alt'], ['A1', '0,5', '0,5', '1', 'a, b, c'], ['A2', '1,5', '0,5', '1', 'd, e']];
  for (const [name, sep] of [['a.csv', ';'], ['b.csv', '\t'], ['c.tsv', '\t'], ['d.txt', '|'], ['e.txt', ';']]) {
    await open(name, rows.map(r => r.join(sep)).join('\r\n'));
    assert.deepEqual(await page.evaluate(() => S.balls.map(b => [b.x, b.y, b.alt.length])), [[0.5, 0.5, 3], [1.5, 0.5, 2]], name);
    await page.evaluate(() => { setNet(S.balls[0], 'N1'); setVolt('1', '1.8'); });
    const want = rows.map((r, i) => [...r, ...(i === 1 ? ['N1', '1.8'] : i ? ['', '1.8'] : ['Net', 'Voltage'])].join(sep)).join('\r\n');
    assert.equal((await exportFile()).toString(), want, name);
  }
  await open('f.csv', 'Pin,X,Y,Bank,Alt\nA1,0,0,1,"a;b;c"\nA2,1,0,1,d;e\n');
  await page.evaluate(() => setVolt('1', '1.8'));
  assert.equal((await exportText())[0], 'Pin,X,Y,Bank,Alt,Voltage');
});

test('a first file without X/Y columns asks for them', async () => {
  await open('a.csv', 'Pin,Bank,Name\nVCC,1,foo\nCLK,1,bar\n');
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

test('Net and Voltage columns are only added when something was entered', async () => {
  await open('a.csv', CSV);
  assert.equal((await exportFile()).toString(), CSV);
  await page.evaluate(() => { setNet(S.balls[0], 'N1'); undo(); });
  assert.equal((await exportFile()).toString(), CSV);
  await page.evaluate(() => setVolt('1', '1.8'));
  assert.deepEqual((await exportText()).slice(0, 2), ['Pin,X,Y,Bank,Name,Voltage', 'A1,0,2,1,foo,1.8']);
  await page.evaluate(() => setNet(S.balls[1], 'N1'));
  assert.deepEqual((await exportText()).slice(0, 3), ['Pin,X,Y,Bank,Name,Voltage,Net', 'A1,0,2,1,foo,1.8,', 'A2,1,2,1,bar,1.8,N1']);
});

test('a bank has one voltage: mixed ones in the file are made the same', async () => {
  await open('a.csv', 'Pin,X,Y,Bank,Voltage\nA1,0,0,1,1.8\nA2,1,0,1,1.8\nA3,2,0,1,3.3\n');
  assert.match(await text('#srcMsg'), /Mixed voltages/);
  assert.equal((await exportText())[3], 'A3,2,0,1,1.8');
});

const at = i => page.evaluate(i => {
  const r = cv.getBoundingClientRect(), [x, y] = toScreen(S.balls[i].x, S.balls[i].y);
  return [r.x + x, r.y + y, S.balls[i].r * S.scale];
}, i);
async function box(i, j) {
  const [x0, y0, r] = await at(i), [x1, y1] = await at(j);
  await page.mouse.move(x0 - r - 5, y0 - r - 5); await page.mouse.down();
  await page.mouse.move(x1 + r, y1 + r, { steps: 3 }); await page.mouse.up();
}
const selected = () => page.evaluate(() => S.sel.map(b => b.pin).sort());

test('select several balls with a box or Ctrl+click and set one net', async () => {
  await open('a.csv', CSV);
  await box(0, 3);
  assert.deepEqual(await selected(), ['A1', 'A2', 'B1', 'B2']);
  assert.match(await text('#selCount'), /4 balls/);
  for (const i of [1, 4]) { const [x, y] = await at(i); await page.keyboard.down('Control'); await page.mouse.click(x, y); await page.keyboard.up('Control'); }
  assert.deepEqual(await selected(), ['A1', 'B1', 'B2', 'C1']);
  await page.fill('#netInput', 'GND'); await page.click('#netApply');
  assert.deepEqual(await page.evaluate(() => S.balls.map(netOf)), ['GND', '', 'GND', 'GND', 'GND', '']);
  // different nets: leaving the empty field alone changes nothing, Clear does
  await box(0, 5);
  assert.equal(await page.getAttribute('#netInput', 'placeholder'), 'Different nets');
  await page.click('#netApply');
  assert.equal(await page.evaluate(() => S.balls.filter(netOf).length), 4);
  await page.click('#netClear');
  assert.equal(await page.evaluate(() => S.balls.filter(netOf).length), 0);
  await page.click('#undo');                                  // one step for all balls
  assert.equal(await page.evaluate(() => S.balls.filter(netOf).length), 4);
});

test('the selection panel sets only the net; voltages are set in the bank list', async () => {
  await open('a.csv', CSV);
  await clickBall(2);
  assert.equal(await page.locator('#selBox input').count(), 1);
  assert.equal(await page.getAttribute('.bank.sel', 'data-b'), '2');
  await page.keyboard.type('CLK');
  await bankInput('2').click(); await page.keyboard.type('3.3');   // the net is applied on going on
  await clickBall(0);
  assert.deepEqual(await page.evaluate(() => [netOf(S.balls[2]), netOf(S.balls[0]), S.volts]), ['CLK', '', { 2: '3.3' }]);
});

test('undo and redo, also across an export', async () => {
  await open('a.csv', CSV);
  assert.ok(await page.isDisabled('#undo'));
  await setNet(0, 'N1'); await setNet(0, 'N2');
  await bankInput('1').fill('1.8'); await page.keyboard.press('Enter');
  const state = () => page.evaluate(() => [netOf(S.balls[0]), voltOf('1'), pendingCount()]);
  await page.click('#undo'); assert.deepEqual(await state(), ['N2', '', 1]);
  await page.keyboard.press('Control+z'); assert.deepEqual(await state(), ['N1', '', 1]);
  await page.click('#redo'); await page.keyboard.press('Control+y');
  assert.deepEqual(await state(), ['N2', '1.8', 2]);
  assert.ok(await page.isDisabled('#redo'));
  await exportFile();
  assert.deepEqual(await state(), ['N2', '1.8', 0]);
  await page.click('#undo'); await page.click('#undo'); await page.click('#undo');
  assert.deepEqual(await state(), ['', '', 2]);
  assert.equal((await exportText())[1], 'A1,0,2,1,foo,,');
  await open('b.csv', CSV);
  assert.ok(await page.isDisabled('#undo') && await page.isDisabled('#redo'));
});

test('view buttons', async () => {
  await open('a.csv', CSV);
  const view = () => page.evaluate(() => [S.rot, S.dispSide, S.panX, +S.scale.toFixed(3)]);
  const [, , , scale] = await view();
  await page.click('#zoomIn'); assert.ok((await view())[3] > scale);
  await page.click('#zoomOut'); assert.equal((await view())[3], scale);
  await page.click('#rotR'); assert.equal((await view())[0], 90);
  await page.click('#rotL'); assert.equal((await view())[0], 0);
  await page.click('#vBottom'); assert.equal((await view())[1], 'bottom');
  await page.click('#vTop');
  await page.click('#mMove'); await box(0, 3);
  assert.ok((await view())[2] > 0);
  assert.deepEqual(await selected(), []);
  await page.click('#fit'); assert.equal((await view())[2], 0);
});

test('find from the top bar', async () => {
  await open('a.csv', CSV);
  await page.fill('#find', 'b1'); await page.click('#findBtn');
  assert.deepEqual(await selected(), ['B1']);
  assert.equal(await text('#findMsg'), '1 match');
  await page.fill('#find', 'ba'); await page.keyboard.press('Enter');
  assert.equal(await text('#findMsg'), 'Match 1 of 2');
  await page.click('#findBtn');
  assert.deepEqual(await selected(), ['B1']);                 // bar, then baz
  await page.fill('#find', 'nope'); await page.click('#findBtn');
  assert.equal(await text('#findMsg'), 'No match');
});

test('buttons show their shortcut in the tooltip', async () => {
  const keys = { undo: 'Ctrl+Z', redo: 'Ctrl+Y', fit: 'F', rotL: 'Shift+R', rotR: 'R', vTop: 'B', vBottom: 'B', find: '/', findBtn: 'Enter', selNone: 'Esc', netApply: 'Enter' };
  for (const [id, k] of Object.entries(keys)) assert.ok((await page.getAttribute('#' + id, 'title')).endsWith(`(${k})`), id);
});

test('a bank and a net are highlighted the same way', async () => {
  await open('a.csv', CSV);
  await page.evaluate(() => setNet(S.balls.slice(0, 2), 'N1'));   // the same balls as bank 1
  const look = async sel => {
    await page.click(sel); await page.mouse.move(700, 60);
    return page.evaluate(sel => {
      const { backgroundColor, outline } = getComputedStyle(document.querySelector(sel).closest('.bank, .vrow'));
      return [balls(), backgroundColor, outline];
    }, sel);
  };
  // without the last pixel row: only partly covered, it blends a little on every redraw
  await page.evaluate(() => { window.balls = () => ctx.getImageData(0, 0, cv.width, cv.height - 1).data.join(); });
  const plain = await page.evaluate(() => balls());
  const bank = await look('.bank[data-b="1"] .nm');
  await page.click('#banksAll');
  const net = await look('.vrow[data-n="N1"] .v');
  assert.ok(bank[0] !== plain);
  assert.ok(bank[0] === net[0], 'balls look different');
  assert.deepEqual(bank.slice(1), net.slice(1));
});

test('several banks and nets can be highlighted together', async () => {
  await open('a.csv', 'Pin,X,Y,Bank,Net\nA1,0,0,1,\nA2,1,0,2,\nA3,2,0,3,GND\nA4,3,0,4,VCC\n');
  await page.click('#cBank');
  const rows = () => page.evaluate(() => [...document.querySelectorAll('.bank.sel, .vrow.sel')].map(r => r.dataset.b ?? r.dataset.n));
  const bank = b => page.click(`.bank[data-b="${b}"] .nm`), net = n => page.click(`.vrow[data-n="${n}"] .v`);
  // what is drawn: a dimmed ball lets the background through
  const bright = () => page.evaluate(() => S.balls.filter(b => {
    const [x, y] = toScreen(b.x, b.y), d = ctx.getImageData((x - b.r * S.scale * .7) * DPR, y * DPR, 1, 1).data;
    return Math.max(d[0], d[1], d[2]) > 150;
  }).map(b => b.pin));
  const ctrl = async f => { await page.keyboard.down('Control'); await f(); await page.keyboard.up('Control'); };
  await bank(1); await bank(2);                               // a plain click: only this one
  assert.deepEqual([await rows(), await bright()], [['2'], ['A2']]);
  await ctrl(() => bank(1)); await ctrl(() => net('GND'));
  assert.deepEqual([await rows(), await bright()], [['1', '2', 'GND'], ['A1', 'A2', 'A3']]);
  await exportFile();                                         // stays when exporting
  assert.deepEqual(await rows(), ['1', '2', 'GND']);
  await ctrl(() => bank(1));                                  // again: removes it
  assert.deepEqual(await rows(), ['2', 'GND']);
  await net('GND');
  assert.deepEqual(await rows(), ['GND']);
  await net('GND');                                           // the only one: ends it
  assert.deepEqual([await rows(), await bright()], [[], ['A1', 'A2', 'A3', 'A4']]);
  await bank(1); await ctrl(() => net('VCC')); await page.click('#netsAll');
  assert.deepEqual(await rows(), []);
  // a net that no longer exists doesn't leave everything dimmed
  await net('GND'); await page.evaluate(() => setNet(S.balls[2], ''));
  assert.equal((await bright()).length, 4);
  // a selected ball highlights its bank
  await clickBall(0); await bank(2);
  assert.deepEqual([await rows(), await selected()], [['2'], []]);
  await clickBall(0); await ctrl(() => bank(2));
  assert.deepEqual(await rows(), ['1', '2']);
});

test('the net list names up to two balls, and counts more', async () => {
  await open('a.csv', CSV);
  await page.evaluate(() => { setNet(S.balls[0], 'N1'); setNet(S.balls.slice(1, 3), 'N2'); setNet(S.balls.slice(3), 'N3'); });
  assert.deepEqual(await page.locator('.vrow .b').allTextContents(), ['A1', 'A2, B1', '3 balls']);
});

test('balls are colored by net unless bank is chosen', async () => {
  await open('a.csv', CSV);
  const colors = () => page.evaluate(() => S.balls.slice(0, 3).map(ballColor));
  await page.evaluate(() => setNet(S.balls[0], 'N1'));
  let [a, b, c] = await colors();
  assert.ok(a !== b && b === c);                              // only A1 has a net
  await page.click('#cBank');
  [a, b, c] = await colors();
  assert.ok(a === b && b !== c);
});

test('nets can be hidden and shown again', async () => {
  await open('a.csv', CSV);
  await page.evaluate(() => { setNet(S.balls.slice(0, 2), 'GND'); setNet(S.balls[2], 'CLK'); });
  const eye = n => page.click(`.vrow[data-n="${n}"] .eye`);
  const hidden = () => page.evaluate(() => S.balls.filter(isHidden).map(b => b.pin));
  const filled = i => page.evaluate(i => {
    const b = S.balls[i], [x, y] = toScreen(b.x, b.y), d = ctx.getImageData((x - b.r * S.scale * .7) * DPR, y * DPR, 1, 1).data;
    return Math.max(d[0], d[1], d[2]) > 50;
  }, i);
  const before = (await exportFile()).toString();
  assert.equal(await filled(0), true);
  await eye('GND');
  assert.deepEqual([await hidden(), await filled(0), await filled(2)], [['A1', 'A2'], false, true]);
  assert.equal((await exportFile()).toString(), before);      // only the view changes
  await box(0, 3);                                            // not picked by a box
  assert.deepEqual(await selected(), ['B1', 'B2']);
  await page.keyboard.press('Escape');                        // Esc ends a selection, not the hiding
  assert.deepEqual(await hidden(), ['A1', 'A2']);
  await eye('GND');
  assert.deepEqual([await hidden(), await filled(0)], [[], true]);
  await clickBall(0); await eye('GND');                       // hiding a selected net deselects it
  assert.deepEqual([await selected(), await hidden()], [[], ['A1', 'A2']]);
  await page.fill('#find', 'A2'); await page.press('#find', 'Enter');     // finding it shows it
  assert.deepEqual([await selected(), await hidden()], [['A2'], []]);
  await eye('GND'); await eye('CLK'); await page.click('#netsAll');
  assert.deepEqual(await hidden(), []);
  await eye('GND'); await page.click('.vrow[data-n="GND"] .v');           // so does highlighting it
  assert.deepEqual(await hidden(), []);
});

test('a file without X/Y can be drawn from the ball names, after a warning', async () => {
  const at = () => page.evaluate(() => Object.fromEntries(S.balls.map(b => [b.pin, [b.x, b.y]])));
  const popup = page.locator('#namesDialog');
  const src = 'Device XC7 pinout\n\nPin,Pin Name,Bank\nA2,IO_1,14\nB1,IO_2,14\nH1,IO_3,15\nJ1,IO_4,15\nAA3,GND,NA\nMH1,,\nTotal Number of Pins,5,\n';
  await page.selectOption('#srcConv', 'bottom-down').catch(() => {});        // hidden before a file is open
  await open('pinout.csv', src);
  assert.match(await popup.innerText(), /5 of 7 rows.*evenly spaced/s);
  await popup.getByText('Cancel').click();                                  // nothing is drawn, the button stays
  assert.deepEqual([await at(), await text('#srcMsg')], [{}, 'Select the X and Y columns.']);
  await page.click('#useNames');
  await popup.getByText('Draw from ball names').click();
  // I is no row letter: J follows H
  assert.deepEqual(await at(), { A2: [2, -1], B1: [1, -2], H1: [1, -8], J1: [1, -9], AA3: [3, -21] });
  assert.match(await text('#srcMsg'), /^No X\/Y columns: drawn from the ball names/);
  assert.match(await text('#stSkip'), /^2 rows skipped/);
  assert.equal(await page.isDisabled('#srcConv'), true);
  // A1 is at the top left from the top, at the top right from the bottom
  const side = () => page.evaluate(() => { const p = n => toScreen(...(b => [b.x, b.y])(S.balls.find(b => b.pin === n)));
    return [p('A2')[0] > p('B1')[0], p('A2')[1] < p('B1')[1]]; });
  assert.deepEqual(await side(), [true, true]);
  await page.click('#vBottom');
  assert.deepEqual(await side(), [false, true]);
  // edits are saved without adding X/Y
  await page.evaluate(() => { setVolt('14', '1.8'); setNet(S.balls[0], 'CLK'); });
  const lines = await exportText();
  assert.equal(lines[2], 'Pin,Pin Name,Bank,Net,Voltage');
  assert.equal(lines[3], 'A2,IO_1,14,CLK,1.8');
  // the next file asks again; one with X/Y doesn't
  await open('b.csv', 'Pin,Bank\nA1,1\nA2,1\n');
  assert.equal(await popup.isVisible(), true);
  await page.keyboard.press('Escape');
  await open('c.csv', CSV);
  assert.equal(await popup.isVisible(), false);
  assert.equal(await page.isDisabled('#srcConv'), false);
});

test('real X/Y columns replace the drawing from ball names', async () => {
  await open('a.csv', 'Pin,Bank,Across,Down\nA1,1,0,0\nA2,1,5,0\nB1,1,0,5\n');
  await page.click('#namesDialog .primary');
  assert.equal(await page.evaluate(() => S.byName), true);
  await page.selectOption('#mapX', '2'); await page.selectOption('#mapY', '3');
  assert.deepEqual(await page.evaluate(() => [S.byName, S.balls[1].x]), [false, 5]);
});
