"use strict";
// Small, fixed dialog protocol; the engine still validates every selected path.
(() => {
  const bridge = window.chrome?.webview;
  const paths = new Set(["/api/select", "/api/report-directory", "/api/migration-preview", "/api/migration-source", "/api/restore-copy"]);
  const pending = new Map();
  let sequence = 0;
  let dialogInFlight = false;
  if (bridge) bridge.addEventListener("message", event => {
    const reply = event?.data;
    if (!reply || typeof reply !== "object" || typeof reply.id !== "string") return;
    const request = pending.get(reply.id);
    if (!request) return;
    pending.delete(reply.id);
    clearTimeout(request.timer);
    dialogInFlight = false;
    if (typeof reply.error === "string" && reply.error) request.reject(Error(reply.error));
    else if (typeof reply.selected_path !== "string") request.reject(Error("Invalid native dialog response"));
    else request.resolve(reply.selected_path);
  });
  window.nmdcDesktopSelection = async (path, body, timeoutMs = 300000) => {
    if (!bridge || body === undefined || !paths.has(path) || body.clear) return body;
    if (dialogInFlight) throw Error("A selection dialog is already open. Complete or cancel it first.");
    dialogInFlight = true;
    const selected_path = await new Promise((resolve, reject) => {
      const id = "dialog-" + (++sequence);
      const timer = setTimeout(() => {
        pending.delete(id);
        dialogInFlight = false;
        reject(Error("Folder selection timed out; close the dialog and retry."));
      }, timeoutMs);
      pending.set(id, { resolve, reject, timer });
      try { bridge.postMessage({ id, path }); }
      catch (error) {
        clearTimeout(timer);
        pending.delete(id);
        dialogInFlight = false;
        reject(error);
      }
    });
    return { ...body, selected_path };
  };
})();
