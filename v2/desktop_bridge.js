"use strict";
// Small, fixed dialog protocol; the engine still validates every selected path.
(() => {
  const bridge = window.chrome?.webview;
  const paths = new Set(["/api/select", "/api/report-directory", "/api/migration-preview", "/api/migration-source", "/api/restore-copy"]);
  const pending = new Map();
  let sequence = 0;
  if (bridge) bridge.addEventListener("message", event => {
    const reply = event.data;
    const request = pending.get(reply?.id);
    if (!request) return;
    pending.delete(reply.id); clearTimeout(request.timer);
    if (reply.error) request.reject(Error(reply.error));
    else if (typeof reply.selected_path !== "string") request.reject(Error("Invalid native dialog response"));
    else request.resolve(reply.selected_path);
  });
  window.nmdcDesktopSelection = async (path, body) => {
    if (!bridge || body === undefined || !paths.has(path) || body.clear) return body;
    const selected_path = await new Promise((resolve, reject) => {
      const id = "dialog-" + (++sequence);
      const timer = setTimeout(() => { pending.delete(id); reject(Error("Folder selection timed out; close the dialog and retry.")); }, 300000);
      pending.set(id, {resolve, reject, timer});
      try { bridge.postMessage({id, path}); }
      catch (error) { clearTimeout(timer); pending.delete(id); reject(error); }
    });
    return {...body, selected_path};
  };
})();
