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

  console.log('Desktop dialog bridge allowlist, reentrancy, timeout, schema, cancel and error PASS');
})().catch(error => { console.error(error); process.exitCode = 1; });
