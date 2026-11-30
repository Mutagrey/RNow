// Installed by the Chrome test runner before navigation. This file is outside web/.
(() => {
  const transport = new EventTarget();
  const fixture = {
    cell: "исходное", counter: 1, writes: 0,
    change(value) { this.cell = value; this.counter++; },
    revision() { return this.counter.toString(16).padStart(64, "0"); }
  };
  transport.postMessage = request => {
    const { method, params, id } = request;
    let result, error;
    if (method === "app.info") {
      result = { name: "RNow", appId: "fixture", appName: "Тестовый bridge", hostMode: "modeless",
        architecture: "test", workbook: "TEST.xlsx", activeSheet: "Data", version: fixture.productVersion,
        pageId: "test-page", sessionId: "test-session", protocolVersion: fixture.contract.version,
        commands: fixture.contract.operations, capabilities: { read: true, write: true, rangeRevision: true } };
    } else if (request.sessionId !== "test-session" || request.pageId !== "test-page") {
      error = { code: "STALE_SESSION", message: "Test session mismatch" };
    } else if (method === "excel.sheets") result = { sheets: [{ name: "Data", visible: true, protected: false }] };
    else if (method === "excel.readRange") result = { sheet: "Data", address: "A1", rows: 1, columns: 1,
      values: [[fixture.cell]], revision: fixture.revision() };
    else if (method === "excel.writeRange") {
      fixture.writes++;
      if (params.expectedRevision !== fixture.revision()) error = { code: "CONFLICT", message: "Test revision changed" };
      else {
        fixture.change(params.values[0][0]);
        result = { sheet: "Data", address: "A1", writtenRows: 1, writtenColumns: 1, verified: true };
      }
    } else error = { code: "METHOD_NOT_FOUND", message: method };
    queueMicrotask(() => transport.dispatchEvent(new MessageEvent("message", {
      data: error ? { v: 1, id, ok: false, error } : { v: 1, id, ok: true, result }
    })));
  };
  window.RNowTestFixture = fixture;
  window.chrome.webview = transport;
})();
