"use strict";
/* The page's side of the desktop app (desktop/src/main.rs): open, save and follow a file on disk.
   In a browser none of this runs. */
if (Desktop) {
  const { invoke } = Desktop.core;
  const fail = (what, e) => alert(`${what}: ${e?.message || e}`);
  const bytesOf = buf => new Uint8Array(buf);
  let busy = false, seen = null;       // seen: a new stamp, taken as final once it is the same twice

  // Reads a file while nobody is writing it.
  async function readStable(id) {
    const before = await invoke('stamp', { id });
    const bytes = bytesOf(await invoke('read', { id }));
    if (await invoke('stamp', { id }) !== before) throw new Error('the file is being written, try again');
    return { bytes, stamp: before };
  }
  async function openHandle(h) {
    if (!h || !confirmDiscard()) return;
    try {
      const { bytes, stamp } = await readStable(h.id);
      const { wb, source } = parseFile(h.name, bytes);
      openWorkbook(wb, h.name, true, { source, file: { ...h, stamp } });
      notice('');
    } catch (e) { fail('Could not read file', e); }
  }

  // what is typed but not yet entered; a reload would wipe it
  function typing() {
    const a = document.activeElement;
    return (S.popBall && $('#popNet').value.trim() !== netOf(S.popBall)) ||
      (a?.dataset?.b != null && a.value !== voltOf(a.dataset.b));
  }
  async function reload() {
    const file = S.file;
    const { bytes, stamp } = await readStable(file.id);
    if (S.file !== file) return;
    const { wb, source } = parseFile(file.name, bytes);
    reopenWorkbook(wb, { source, file: { ...file, stamp } });
    notice('Reloaded: the file was changed by another program.', 5000);
  }
  async function poll() {
    const file = S.file;
    if (!file || busy) return;
    let now; try { now = await invoke('stamp', { id: file.id }); } catch { return; }   // being replaced, or gone for now
    if (busy || S.file !== file) return;
    if (now === file.stamp) { seen = null; return; }
    if (now !== seen) { seen = now; return; }
    if (pendingCount() || typing()) notice('The file was changed by another program.', 0, true);
    else { busy = true; try { await reload(); } catch { /* tried again at the next poll */ } finally { busy = false; } }
  }

  let noticeTimer;
  function notice(text, ms = 0, withReload = false) {
    clearTimeout(noticeTimer);
    if ($('#noticeText').textContent !== text) $('#noticeText').textContent = text;
    $('#noticeReload').hidden = !withReload;
    $('#notice').hidden = !text;
    if (ms) noticeTimer = setTimeout(() => notice(''), ms);
  }
  $('#noticeReload').onclick = async () => {
    if (busy || !confirmDiscard()) return;
    busy = true;
    try { await reload(); } catch (e) { fail('Could not reload', e); } finally { busy = false; }
  };

  async function save() {
    if (busy || !canSave()) return;
    commitNet();
    if (document.activeElement?.dataset?.b != null) document.activeElement.blur();   // enters a typed voltage
    if (!pendingCount()) return;
    busy = true;
    try {
      const file = S.file, built = buildFile();
      const write = stamp => invoke('save', built.bytes, { headers: { 'file-id': String(file.id), 'file-stamp': stamp } });
      let stamp = await write(file.stamp);
      if (stamp === null) {
        if (!confirm(`${file.name} was changed by another program since you opened it. Overwrite it, losing those changes?`)) return;
        stamp = await write(await invoke('stamp', { id: file.id }));
        if (stamp === null) throw new Error('the file changed again, try once more');
      }
      if (S.file !== file) return;
      file.stamp = stamp;
      finishExport(built);
      notice(`Saved ${file.name}`, 3000);
    } catch (e) { fail('Not saved (if the file is open in Excel, close it there first)', e); } finally { busy = false; }
  }

  Desktop.saveCopy = async built => {
    const ok = await invoke('save_copy', built.bytes, { headers: { 'file-id': S.file ? String(S.file.id) : 'none' } });
    // the original still needs the changes, unless it is of a kind that can't be saved in place
    if (ok && !canSave()) finishExport(built);
  };

  $('#save').hidden = false;
  $('#save').onclick = save;
  $('#export').textContent = 'Save a copy…';
  $('#export').title = 'Save a copy of the file with the Net and Voltage columns filled in';
  $('#fileHint').textContent = 'Save writes the nets and voltages into the file itself; everything else in it, including formatting, ' +
    'stays as it is. The first save keeps a .bga-backup copy next to it. If another program changes the file, it is reloaded. ' +
    '.xls and .ods files can only be saved as a copy, without formatting.';
  $('#fileLabel').onclick = async e => {
    e.preventDefault();
    try { await openHandle(await invoke('pick')); } catch (err) { fail('Could not open', err); }
  };
  window.addEventListener('keydown', e => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
    const k = e.key.toLowerCase();
    if (k === 's') { e.preventDefault(); e.shiftKey ? exportFile() : save(); }
    else if (k === 'o') { e.preventDefault(); $('#fileLabel').click(); }
  }, true);
  const { listen } = Desktop.event;
  Promise.all([
    listen('file-dropped', e => openHandle(e.payload)),
    listen('close-requested', () => {
      if (!confirmDiscard()) return;
      S.nets = {}; S.volts = {};
      invoke('quit');
    }),
  ]).then(() => invoke('startup')).then(openHandle).catch(e => fail('Could not start', e));
  setInterval(poll, 1000);
  updateDirty();
}
