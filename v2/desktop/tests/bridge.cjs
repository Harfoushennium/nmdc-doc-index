const vm = require('node:vm');
const fs = require('node:fs');
const path = require('node:path');
const assert = require('node:assert/strict');
const source = fs.readFileSync(path.join(__dirname, '../../desktop_bridge.js'), 'utf8');

(async () => {
  // Browser passthrough when WebView2 bridge is absent.
  const browser = { window: {}, setTimeout, clearTimeout };
  vm.runInNewContext(source, browser);
  const body = { full: true };
  assert.equal(await browser.window.nmdcDesktopSelection('/api/select', body), body);

  // Native WebView2 roundtrips.
  let listener;
  const sent = [];
  const native = {
    window: {
      chrome: {
        webview: {
          addEventListener: (_, fn) => { listener = fn; },
          postMessage: m => sent.push(m),
        },
      },
    },
    setTimeout,
    clearTimeout,
  };
  vm.runInNewContext(source, native);

  // Disallowed endpoint and clear=true pass through without messaging host.
  assert.equal(await native.window.nmdcDesktopSelection('/api/approve', body), body);
  assert.equal(sent.length, 0);
  const clear = { clear: true };
  assert.equal(await native.window.nmdcDesktopSelection('/api/migration-source', clear), clear);
  assert.equal(sent.length, 0);

  // All 5 allowed paths resolve cleanly; unrelated/malformed IDs are ignored.
  const allowed = [
    ['/api/select', 'D:\\DATA with spaces 日本語'],
    ['/api/report-directory', 'D:\\Outside Reports'],
    ['/api/migration-preview', 'D:\\Legacy V1'],
    ['/api/migration-source', 'D:\\Moved DATA'],
    ['/api/pick-workbook', 'D:\\Exports\\Index.xlsx'],
    ['/api/restore-copy', 'D:\\Backups\\bundle.zip'],
  ];
  for (let i = 0; i < allowed.length; i++) {
    const [endpoint, chosen] = allowed[i];
    const req = native.window.nmdcDesktopSelection(endpoint, {});
    // Reentrant call while dialog is open must reject immediately without posting.
    await assert.rejects(native.window.nmdcDesktopSelection('/api/select', {}), /already open/);
    assert.equal(sent.length, i + 1);
    listener({ data: null });
    listener({ data: { id: 'unrelated', selected_path: 'ignored' } });
    listener({ data: { id: sent[i].id, selected_path: chosen } });
    assert.equal((await req).selected_path, chosen);
  }

  // Cancel returns empty string; error rejects cleanly; malformed selected_path rejects.
  let req = native.window.nmdcDesktopSelection('/api/restore-copy', {});
  listener({ data: { id: sent[sent.length - 1].id, selected_path: '' } });
  assert.equal((await req).selected_path, '');

  req = native.window.nmdcDesktopSelection('/api/select', {});
  listener({ data: { id: sent[sent.length - 1].id, error: 'selection failed' } });
  await assert.rejects(req, /selection failed/);

  req = native.window.nmdcDesktopSelection('/api/select', {});
  listener({ data: { id: sent[sent.length - 1].id, selected_path: 42 } });
  await assert.rejects(req, /Invalid native dialog response/);

  // Timeout cleans up in-flight lock so subsequent selections still succeed.
  await assert.rejects(native.window.nmdcDesktopSelection('/api/select', {}, 20), /timed out/);
  req = native.window.nmdcDesktopSelection('/api/select', {});
  listener({ data: { id: sent[sent.length - 1].id, selected_path: 'D:\\AfterTimeout' } });
  assert.equal((await req).selected_path, 'D:\\AfterTimeout');

  // Native Save As download lifecycle (completed, cancelled, failed) + blob revocation only after completion.
  let blobSeq = 0;
  const revoked = [];
  const clicked = [];
  const nativeDl = {
    window: {
      chrome: {
        webview: {
          addEventListener: (_, fn) => { listener = fn; },
          postMessage: m => sent.push(m),
        },
      },
    },
    URL: {
      createObjectURL: () => `blob:http://127.0.0.1:41234/item-${++blobSeq}`,
      revokeObjectURL: u => revoked.push(u),
    },
    document: {
      createElement: () => ({
        click() { clicked.push({ href: this.href, download: this.download }); },
      }),
    },
    setTimeout,
    clearTimeout,
  };
  vm.runInNewContext(source, nativeDl);

  let savePromise = nativeDl.window.nmdcDesktopSaveDownload({}, 'NMDC Export 日本語.xlsx');
  assert.equal(revoked.length, 0);
  listener({ data: { type: 'export-download', uri: clicked[0].href, status: 'completed', filename: 'Saved 日本語.xlsx', error: '' } });
  const r1 = await savePromise;
  assert.deepEqual({ status: r1.status, filename: r1.filename, error: r1.error }, { status: 'completed', filename: 'Saved 日本語.xlsx', error: '' });
  assert.deepEqual(revoked, [clicked[0].href]);

  savePromise = nativeDl.window.nmdcDesktopSaveDownload({}, 'NMDC_DOCUMENT_INDEX.xlsx');
  listener({ data: { type: 'export-download', uri: clicked[1].href, status: 'cancelled', filename: 'NMDC_DOCUMENT_INDEX.xlsx', error: '' } });
  assert.equal((await savePromise).status, 'cancelled');
  assert.equal(revoked.length, 2);

  savePromise = nativeDl.window.nmdcDesktopSaveDownload({}, 'NMDC_INDEX_PARTS.zip');
  listener({ data: { type: 'export-download', uri: clicked[2].href, status: 'failed', filename: 'NMDC_INDEX_PARTS.zip', error: 'AccessDenied' } });
  const r3 = await savePromise;
  assert.deepEqual({ status: r3.status, filename: r3.filename, error: r3.error }, { status: 'failed', filename: 'NMDC_INDEX_PARTS.zip', error: 'AccessDenied' });
  assert.equal(revoked.length, 3);

  // Close coordination: flush-saves awaits async draft/flag saves before replying ok/error.
  const flushPosted = [];
  let flushListener;
  let flushResolved = false;
  const nativeFlush = {
    window: {
      chrome: {
        webview: {
          addEventListener: (_, fn) => { flushListener = fn; },
          postMessage: m => flushPosted.push(m),
        },
      },
      nmdcFlushPendingSaves: async () => {
        await new Promise(r => setTimeout(r, 15));
        flushResolved = true;
        return { ok: true, dirty: true, error: '' };
      },
    },
    setTimeout,
    clearTimeout,
  };
  vm.runInNewContext(source, nativeFlush);
  flushListener({ data: { type: 'flush-saves', id: 'flush-1' } });
  assert.equal(flushPosted.length, 0);
  await new Promise(r => setTimeout(r, 40));
  assert.equal(flushResolved, true);
  assert.equal(flushPosted.length, 1);
  assert.deepEqual(
    { type: flushPosted[0].type, id: flushPosted[0].id, ok: flushPosted[0].ok, error: flushPosted[0].error },
    { type: 'flush-saves-result', id: 'flush-1', ok: true, error: '' }
  );

  nativeFlush.window.nmdcFlushPendingSaves = async () => ({ ok: false, dirty: true, error: 'Disk full' });
  flushListener({ data: { type: 'flush-saves', id: 'flush-2' } });
  await new Promise(r => setTimeout(r, 20));
  assert.deepEqual(
    { type: flushPosted[1].type, id: flushPosted[1].id, ok: flushPosted[1].ok, error: flushPosted[1].error },
    { type: 'flush-saves-result', id: 'flush-2', ok: false, error: 'Disk full' }
  );

  assert.equal(browser.window.nmdcDesktopRequestClose(), false);
  assert.equal(nativeFlush.window.nmdcDesktopRequestClose(), true);
  assert.equal(flushPosted[2].type, 'request-close');
  assert.match(flushPosted[2].id, /^close-/);
  console.log('Desktop dialog, Save As download, native close request and flush-saves coordination bridge PASS');
})().catch(error => { console.error(error); process.exitCode = 1; });
