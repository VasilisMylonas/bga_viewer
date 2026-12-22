'use strict';
// The page's side of the desktop app, with the commands of desktop/src/main.rs replaced by a fake disk.
const { test, before, after, beforeEach, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { chromium } = require('playwright');

const HTML = path.resolve(process.env.VIEWER_HTML || path.join(__dirname, '../dist/bga_viewer.html'));
const CSV = 'Pin,X,Y,Bank,Net,Voltage\nA1,0,0,1,,\nA2,1,0,2,,\n';
let browser, page, dialogs, errors, acceptDialogs;

function fakeTauri(csv) {
  const enc = t => new TextEncoder().encode(t);
  const disk = window.disk = { files: [{ name: 'a.csv', bytes: enc(csv), v: 1 }], startup: 0, copies: [], quit: false, copyOk: true };
  disk.write = (t, i = 0) => { disk.files[i].bytes = typeof t === 'string' ? enc(t) : t; disk.files[i].v++; };
  disk.text = (i = 0) => new TextDecoder().decode(disk.files[i].bytes);
  const handle = i => ({ id: i, name: disk.files[i].name, path: 'C:\\' + disk.files[i].name }), listeners = {};
  disk.emit = (name, payload) => listeners[name]({ payload });
  disk.drop = i => disk.emit('file-dropped', handle(i));
  const commands = {
    startup: () => disk.startup === null ? null : handle(disk.startup),
    pick: () => handle(disk.pick),
    stamp: ({ id }) => 'v' + disk.files[id].v,
    read: ({ id }) => disk.files[id].bytes.slice().buffer,
    save: async (bytes, { headers }) => {
      if (disk.gate) await disk.gate;
      if (disk.error) throw disk.error;
      const f = disk.files[+headers['file-id']];
      if (headers['file-stamp'] !== 'v' + f.v) return null;
      f.bytes = bytes; return 'v' + ++f.v;
    },
    save_copy: bytes => { if (disk.copyOk) disk.copies.push(new TextDecoder().decode(bytes)); return disk.copyOk; },
    quit: () => { disk.quit = true; },
  };
  window.__TAURI__ = {
    core: { invoke: async (cmd, args, options) => commands[cmd](args, options) },
    event: { listen: async (name, fn) => { listeners[name] = fn; } },
  };
}

before(async () => { browser = await chromium.launch(); });
after(async () => { await browser?.close(); });
beforeEach(async () => {
  dialogs = []; errors = []; acceptDialogs = true;
  page = await browser.newPage({ viewport: { width: 1300, height: 800 } });
  page.setDefaultTimeout(6000);
  page.on('dialog', d => { dialogs.push(d.message()); return acceptDialogs ? d.accept() : d.dismiss(); });
  page.on('pageerror', e => errors.push(e.message));
  await page.addInitScript(fakeTauri, CSV);
  await page.goto(pathToFileURL(HTML).href);
  await page.waitForFunction(() => S.fileName === 'a.csv');
});
afterEach(async () => { await page.close(); assert.deepEqual(errors, []); });

const setNet = (i, n) => page.evaluate(([i, n]) => setNet(S.balls[i], n), [i, n]);
const disk = () => page.evaluate(() => window.disk.text());
const saved = () => page.waitForFunction(() => document.querySelector('#noticeText').textContent.startsWith('Saved'));

test('opens the startup file and saves into it, more than once', async () => {
  await setNet(0, 'N1');
  assert.match(await page.textContent('#changes'), /1 change not saved/);
  await page.keyboard.press('Control+s'); await saved();
  assert.equal(await disk(), CSV.replace('A1,0,0,1,', 'A1,0,0,1,N1'));
  assert.equal(await page.textContent('#fname'), 'a.csv');
  // a voltage that is still being typed is saved too
  await page.locator('#banks input').nth(1).fill('1.8');
  await page.keyboard.press('Control+s');
  await page.waitForFunction(() => window.disk.text().includes('A2,1,0,2,,1.8'));
  assert.deepEqual(dialogs, []);
});

test('an edit made while saving stays pending', async () => {
  await page.evaluate(() => { window.disk.gate = new Promise(r => { window.disk.go = r; }); });
  await setNet(0, 'N1');
  await page.click('#save');
  await setNet(0, 'N2'); await setNet(1, 'N3');
  await page.evaluate(() => window.disk.go()); await saved();
  assert.match(await disk(), /A1,0,0,1,N1,\nA2,1,0,2,,/);
  assert.match(await page.textContent('#changes'), /2 changes not saved/);
  await page.click('#save');
  await page.waitForFunction(() => /N2,\nA2,1,0,2,N3/.test(window.disk.text()));
});

test('a failed save keeps the changes', async () => {
  await page.evaluate(() => { window.disk.error = 'used by another process'; });
  await setNet(0, 'N1');
  await page.click('#save');
  await page.waitForFunction(() => !document.querySelector('#save').disabled);
  await assert.doesNotReject(async () => { while (!dialogs.length) await page.waitForTimeout(20); });
  assert.match(dialogs[0], /Not saved.*used by another process/);
  assert.equal(await disk(), CSV);
  assert.match(await page.textContent('#changes'), /1 change not saved/);
});

test('reloads when another program changes the file, keeping columns and view', async () => {
  await page.selectOption('#mapBank', '0');
  await page.evaluate(() => { S.scale = 123; S.panX = 7; window.disk.write(window.disk.text().replace('A2,1,0,2,,', 'A2,1,0,2,EXT,')); });
  await page.waitForFunction(() => netOf(S.balls[1]) === 'EXT');
  assert.deepEqual(await page.evaluate(() => [S.map.bank, S.scale, S.panX]), [0, 123, 7]);
  // another table: columns are detected again
  await page.evaluate(() => window.disk.write('X,Y,Pin\n5,6,B7\n'));
  await page.waitForFunction(() => S.balls.length === 1 && S.balls[0].pin === 'B7');
});

test('an outside change does not wipe pending edits, nor is it overwritten unasked', async () => {
  await setNet(0, 'MINE');
  const theirs = CSV.replace('A2,1,0,2,,', 'A2,1,0,2,EXT,');
  await page.evaluate(t => window.disk.write(t), theirs);
  await page.waitForSelector('#noticeReload:visible');
  assert.equal(await page.evaluate(() => netOf(S.balls[0])), 'MINE');
  acceptDialogs = false;
  await page.click('#save');
  while (!dialogs.length) await page.waitForTimeout(20);
  assert.match(dialogs[0], /changed by another program/);
  assert.equal(await disk(), theirs);
  acceptDialogs = true;
  await page.click('#noticeReload');
  await page.waitForFunction(() => netOf(S.balls[1]) === 'EXT');
  assert.equal(await page.evaluate(() => netOf(S.balls[0])), '');
});

test('a copy leaves the changes pending for the file itself', async () => {
  await setNet(0, 'N1');
  await page.click('#export');
  await page.waitForFunction(() => window.disk.copies.length === 1);
  assert.match(await page.evaluate(() => window.disk.copies[0]), /A1,0,0,1,N1/);
  assert.equal(await disk(), CSV);
  assert.match(await page.textContent('#changes'), /1 change not saved/);
});

test('XLS can only be saved as a copy', async () => {
  await page.evaluate(() => {
    const wb = XLSX.read('Pin,X,Y,Bank\nA1,0,0,1\nA2,1,0,1', { type: 'string' });
    window.disk.files.push({ name: 'b.xls', bytes: new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'biff8' })), v: 1 });
    window.disk.drop(1);
  });
  await page.waitForFunction(() => S.fileName === 'b.xls');
  assert.ok(await page.isDisabled('#save'));
  await setNet(0, 'N1');
  await page.evaluate(() => { window.disk.copyOk = false; });
  await page.click('#export');                                // cancelled
  assert.match(await page.textContent('#changes'), /1 change not exported/);
  await page.evaluate(() => { window.disk.copyOk = true; });
  await page.click('#export');
  await page.waitForFunction(() => !pendingCount());
});

test('asks before closing with pending changes', async () => {
  await setNet(0, 'N1');
  acceptDialogs = false;
  await page.evaluate(() => window.disk.emit('close-requested'));
  assert.equal(await page.evaluate(() => window.disk.quit), false);
  acceptDialogs = true;
  await page.evaluate(() => window.disk.emit('close-requested'));
  assert.equal(await page.evaluate(() => window.disk.quit), true);
  assert.equal(dialogs.length, 2);
});
