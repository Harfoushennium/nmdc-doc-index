"use strict";
// Small, fixed desktop bridge; the engine remains authoritative for all validations.
(() => {
  const bridge = window.chrome?.webview;
  const paths = new Set(["/api/select", "/api/report-directory", "/api/migration-preview", "/api/migration-source", "/api/restore-copy"]);
  const pending = new Map();
  const pendingDownloads = new Map();
  let sequence = 0;
  let dialogInFlight = false;

  if (bridge) bridge.addEventListener("message", event => {
    const reply = event?.data;
    if (!reply || typeof reply !== "object") return;
    if (reply.type === "export-download" && typeof reply.uri === "string") {
      const dl = pendingDownloads.get(reply.uri);
      if (!dl) return;
      pendingDownloads.delete(reply.uri);
      clearTimeout(dl.timer);
      dl.resolve({
        status: typeof reply.status === "string" ? reply.status : "failed",
        filename: typeof reply.filename === "string" ? reply.filename : dl.filename,
        error: typeof reply.error === "string" ? reply.error : "",
      });
      return;
    }
    if (typeof reply.id !== "string") return;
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

  window.nmdcDesktopSaveDownload = async (blob, filename, timeoutMs = 300000) => {
    const url = URL.createObjectURL(blob);
    const trigger = () => {
      const a = document.createElement("a");
      a.href = url;
      a.download = filename;
      a.click();
    };
    if (!bridge) {
      trigger();
      setTimeout(() => URL.revokeObjectURL(url), 60000);
      return { status: "completed", filename, error: "" };
    }
    try {
      return await new Promise(resolve => {
        const timer = setTimeout(() => {
          pendingDownloads.delete(url);
          resolve({ status: "failed", filename, error: "Export save timed out; close Save As and retry." });
        }, timeoutMs);
        pendingDownloads.set(url, { resolve, timer, filename });
        trigger();
      });
    } finally {
      URL.revokeObjectURL(url);
    }
  };
})();
