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
async function setNet(i, net) { await clickBall(i); await page.fill('#popNet', net); await page.keyboard.press('Enter'); }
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
    assert.equal((await exportText())[0], ['Pin', 'X', 'Y', 'Bank', 'Alt', 'Net', 'Voltage'].join(sep), name);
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
