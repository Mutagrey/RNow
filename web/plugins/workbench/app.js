/* Excel editor controller/model. Transport: bridge.js; workbench chrome: shell.js. */
(function (global) {
  "use strict";

  const DEFAULT_MAX_CELLS = 10000;
  const PAGE_ROWS = 24;
  const PAGE_COLUMNS = 12;
  const NUMBER_TOKEN = /^-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?$/;

  const createRpcClient = global.RNBridge.createClient;

  function parseCellAddress(value) {
    const match = /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})$/.exec(value);
    if (!match) throw new Error("Введите адрес A1 или A1:C5 без имени листа и внешних ссылок.");
    const letters = match[1].toUpperCase();
    let column = 0;
    for (const letter of letters) column = column * 26 + letter.charCodeAt(0) - 64;
    const row = Number(match[2]);
    if (column > 16384 || row > 1048576) throw new Error("Адрес выходит за пределы листа Excel.");
    return { row: row, column: column, address: letters + row };
  }

  function parseAddress(value, maxCells) {
    if (typeof value !== "string") throw new Error("Адрес должен быть строкой.");
    const parts = value.trim().split(":");
    if (parts.length > 2) throw new Error("Укажите один прямоугольный диапазон.");
    const first = parseCellAddress(parts[0]);
    const last = parseCellAddress(parts.length === 2 ? parts[1] : parts[0]);
    if (last.row < first.row || last.column < first.column) throw new Error("Конец диапазона должен быть ниже и правее его начала.");
    const rows = last.row - first.row + 1;
    const columns = last.column - first.column + 1;
    if (rows * columns > (maxCells || DEFAULT_MAX_CELLS)) throw new Error("Диапазон превышает лимит ячеек.");
    return { address: first.address === last.address ? first.address : first.address + ":" + last.address,
      row: first.row, column: first.column, rows: rows, columns: columns, cells: rows * columns };
  }

  function validateMatrix(values, maxCells, forWrite) {
    if (!Array.isArray(values) || values.length === 0 || !Array.isArray(values[0]) || values[0].length === 0) {
      throw new Error("Нужен непустой двумерный массив значений.");
    }
    const columns = values[0].length;
    if (values.length * columns > (maxCells || DEFAULT_MAX_CELLS)) throw new Error("Матрица превышает лимит ячеек.");
    values.forEach(function (row, r) {
      if (!Array.isArray(row) || row.length !== columns) throw new Error("У всех строк должно быть одинаковое число столбцов.");
      row.forEach(function (value, c) {
        const scalar = value === null || typeof value === "string" || typeof value === "boolean" ||
          (typeof value === "number" && Number.isFinite(value));
        if (!scalar) throw new Error("Ячейка [" + (r + 1) + ", " + (c + 1) + "]: требуется текст, число, true, false или null.");
        if (typeof value === "string" && value.length > 32767) throw new Error("В ячейке больше 32 767 символов.");
        if (forWrite && typeof value === "string" && value.includes("\0")) throw new Error("Символ NUL нельзя записать в ячейку Excel.");
        if (forWrite && typeof value === "number" && Number.isInteger(value) && !Number.isSafeInteger(value)) {
          throw new Error("Длинное целое число передайте текстом в двойных кавычках, чтобы сохранить все цифры.");
        }
      });
    });
    return values;
  }

  function parseCellInput(text) {
    if (typeof text !== "string") throw new Error("Содержимое редактора должно быть строкой.");
    if (text === "") return null;
    const trimmed = text.trim();
    let value = text;
    if (trimmed.startsWith('"')) {
      try { value = JSON.parse(trimmed); }
      catch (_) { throw new Error("Для текста в двойных кавычках используйте корректную JSON-строку."); }
      if (typeof value !== "string") throw new Error("Ожидалась строка в двойных кавычках.");
    } else if (trimmed === "null") {
      value = null;
    } else if (trimmed === "true" || trimmed === "false") {
      value = trimmed === "true";
    } else if (NUMBER_TOKEN.test(trimmed)) {
      value = Number(trimmed);
    }
    validateMatrix([[value]], 1, true);
    return value;
  }

  function formatCellInput(value) {
    if (value === null) return "";
    if (typeof value !== "string") return String(value);
    // HTML textareas normalize CR/CRLF. Escaped JSON text preserves the exact
    // original line breaks even when the user edits another part of this cell.
    if (/[\r\n\t]/.test(value)) return JSON.stringify(value);
    try { if (parseCellInput(value) === value) return value; } catch (_) { /* Quote literal text. */ }
    return JSON.stringify(value);
  }

  function createTableModel(values, maxCells) {
    validateMatrix(values, maxCells, false);
    const original = values.map(function (row) { return row.map(formatCellInput); });
    const text = original.map(function (row) { return row.slice(); });
    return {
      rows: values.length,
      columns: values[0].length,
      text: function (r, c) { return text[r][c]; },
      setText: function (r, c, value) {
        if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || c < 0 || r >= text.length || c >= text[0].length || typeof value !== "string") {
          throw new Error("Ячейка редактора не найдена.");
        }
        text[r][c] = value;
      },
      isDirty: function () { return text.some(function (row, r) { return row.some(function (cell, c) { return cell !== original[r][c]; }); }); },
      values: function () {
        return text.map(function (row, r) {
          return row.map(function (cell, c) {
            try { return parseCellInput(cell); }
            catch (error) { throw new Error("Ячейка [" + (r + 1) + ", " + (c + 1) + "]: " + error.message); }
          });
        });
      }
    };
  }

  function columnName(column) {
    let result = "";
    while (column > 0) {
      column -= 1;
      result = String.fromCharCode(65 + column % 26) + result;
      column = Math.floor(column / 26);
    }
    return result;
  }

  function validateReadResult(result, target, maxCells, revisionRequired) {
    if (!result || typeof result.sheet !== "string" || typeof result.address !== "string") throw new Error("В ответе Excel нет адреса диапазона.");
    const returned = parseAddress(result.address, maxCells);
    if (result.sheet !== target.sheet || returned.address !== target.address || result.rows !== target.rows || result.columns !== target.columns) {
      throw new Error("Excel вернул другой диапазон. Данные редактора сохранены.");
    }
    if (revisionRequired && (typeof result.revision !== "string" || !/^[0-9a-f]{64}$/.test(result.revision))) {
      throw new Error("Хост вернул диапазон без корректной ревизии.");
    }
    validateMatrix(result.values, maxCells, false);
    if (result.values.length !== target.rows || result.values[0].length !== target.columns) throw new Error("Размер ответа не совпадает с диапазоном.");
    return result;
  }

  function mount(document) {
    const byId = function (id) { return document.getElementById(id); };
    const ui = {
      status: byId("status"), connect: byId("connect"), workbook: byId("workbook"), version: byId("version"),
      sheet: byId("sheet"), address: byId("address"), selection: byId("selection"), read: byId("read"), write: byId("write"),
      size: byId("range-size"), dirty: byId("dirty"), message: byId("message"), grid: byId("grid"), empty: byId("empty"),
      destination: byId("destination"), activity: byId("activity"), limit: byId("limit"), dateSystem: byId("date-system")
    };
    const shell = global.RNShell.mount(document);
    const client = createRpcClient(global.chrome && global.chrome.webview, {
      onRequest: shell.onRequest, onResponse: shell.onResponse,
      onEvent: function (event) {
        if (event.event === "host.closing" || event.event === "host.closed") {
          state.connected = false; refresh();
          message("info", "Окно хоста закрывается. Незавершённые запросы будут отклонены.");
          client.dispose();
        }
      }
    });
    const state = { connected: false, busy: false, model: null, loaded: null, maxCells: DEFAULT_MAX_CELLS,
      writable: false, readable: false, rangeRevision: false, revision: null, conflict: false, uncertainWrite: false, pageRow: 0, pageColumn: 0 };

    function message(kind, text, code) {
      ui.message.className = "message " + kind;
      ui.message.textContent = text;
      ui.message.hidden = false;
      if (kind === "error") shell.setError(text, code);
    }

    function log(kind, text) {
      const item = document.createElement("li");
      const time = document.createElement("time");
      const description = document.createElement("span");
      item.className = kind;
      time.textContent = new Date().toLocaleTimeString("ru-RU", { hour: "2-digit", minute: "2-digit", second: "2-digit" });
      description.textContent = text;
      item.append(time, description);
      ui.activity.prepend(item);
      while (ui.activity.children.length > 8) ui.activity.lastElementChild.remove();
    }

    function target() {
      if (!ui.sheet.value) throw new Error("Выберите лист связанной книги.");
      return Object.assign({ sheet: ui.sheet.value }, parseAddress(ui.address.value, state.maxCells));
    }

    function matchesLoaded() {
      if (!state.loaded) return false;
      try { const value = target(); return value.sheet === state.loaded.sheet && value.address === state.loaded.address; }
      catch (_) { return false; }
    }

    function refresh() {
      byId("table-pagination").hidden = !state.model || (state.model.rows <= PAGE_ROWS && state.model.columns <= PAGE_COLUMNS);
      byId("prev-rows").disabled = state.busy || !state.model || state.pageRow <= 0;
      byId("next-rows").disabled = state.busy || !state.model || state.pageRow + PAGE_ROWS >= state.model.rows;
      byId("prev-columns").disabled = state.busy || !state.model || state.pageColumn <= 0;
      byId("next-columns").disabled = state.busy || !state.model || state.pageColumn + PAGE_COLUMNS >= state.model.columns;
      ui.connect.disabled = state.busy;
      ui.sheet.disabled = state.busy || !state.connected || !state.readable;
      ui.address.disabled = state.busy || !state.connected || !state.readable;
      ui.selection.disabled = state.busy || !state.connected || !state.readable;
      ui.read.disabled = state.busy || !state.connected || !state.readable;
      ui.write.disabled = state.busy || !state.connected || !state.model || !state.model.isDirty() || !matchesLoaded() || !state.writable || state.uncertainWrite || state.conflict;
      ui.grid.disabled = state.busy || !state.writable || state.uncertainWrite || state.conflict;
      ui.dirty.textContent = state.model && state.model.isDirty() ? "Есть изменения" : state.model ? "Данные загружены" : "";
      ui.dirty.className = state.model && state.model.isDirty() ? "dirty" : "";
      shell.setRange(state.loaded ? state.loaded.sheet + "!" + state.loaded.address : "Не загружен");
      try {
        const value = target();
        ui.size.textContent = value.rows + " × " + value.columns;
        ui.destination.textContent = state.model && !matchesLoaded() ? "Адрес изменён. Сначала загрузите выбранный диапазон." :
          state.conflict ? "Данные в книге изменились. Для продолжения перечитайте диапазон." :
          state.uncertainWrite ? "Результат записи требует проверки. Перечитайте диапазон перед новой записью." :
          !state.writable && state.connected ? "Режим чтения. Изменение книги отключено хостом." :
          "Запись заменит значения «" + value.sheet + "»!" + value.address + ", включая существующие формулы.";
      } catch (error) {
        ui.size.textContent = "—";
        ui.destination.textContent = error.message;
        ui.read.disabled = true;
      }
    }

    function setBusy(value) { state.busy = value; refresh(); }

    function renderGrid() {
      ui.grid.replaceChildren();
      ui.empty.hidden = !!state.model;
      if (!state.model) return;
      const endRow = Math.min(state.pageRow + PAGE_ROWS, state.model.rows);
      const endColumn = Math.min(state.pageColumn + PAGE_COLUMNS, state.model.columns);
      byId("table-page").textContent = "Строки " + (state.pageRow + 1) + "–" + endRow + " из " + state.model.rows +
        " · столбцы " + columnName(state.loaded.column + state.pageColumn) + "–" + columnName(state.loaded.column + endColumn - 1);
      const table = document.createElement("table");
      table.className = "data-table";
      const caption = document.createElement("caption");
      caption.className = "sr-only";
      caption.textContent = "Редактор диапазона " + state.loaded.sheet + "!" + state.loaded.address;
      table.append(caption);
      const head = document.createElement("thead");
      const header = document.createElement("tr");
      const corner = document.createElement("th");
      corner.className = "corner";
      corner.textContent = "№";
      header.append(corner);
      for (let c = state.pageColumn; c < endColumn; c += 1) {
        const cell = document.createElement("th");
        cell.scope = "col";
        cell.textContent = columnName(state.loaded.column + c);
        header.append(cell);
      }
      head.append(header);
      table.append(head);
      const body = document.createElement("tbody");
      for (let r = state.pageRow; r < endRow; r += 1) {
        const row = document.createElement("tr");
        const label = document.createElement("th");
        label.scope = "row";
        label.textContent = String(state.loaded.row + r);
        row.append(label);
        for (let c = state.pageColumn; c < endColumn; c += 1) {
          const cell = document.createElement("td");
          const editor = document.createElement("textarea");
          editor.rows = 1;
          editor.value = state.model.text(r, c);
          editor.spellcheck = false;
          editor.setAttribute("aria-label", columnName(state.loaded.column + c) + (state.loaded.row + r));
          editor.addEventListener("input", function () {
            state.model.setText(r, c, editor.value);
            cell.classList.add("edited");
            refresh();
          });
          cell.append(editor);
          row.append(cell);
        }
        body.append(row);
      }
      table.append(body);
      ui.grid.append(table);
    }

    function applySnapshot(result, selected) {
      validateReadResult(result, selected, state.maxCells, state.rangeRevision);
      state.model = createTableModel(result.values, state.maxCells);
      state.loaded = selected;
      state.revision = result.revision;
      state.uncertainWrite = false;
      state.conflict = false;
    }

    async function connect() {
      if (state.busy) return;
      setBusy(true);
      ui.status.className = "status waiting";
      ui.status.textContent = "Подключаемся…";
      try {
        const info = await client.request("app.info", {});
        if (!info || typeof info.workbook !== "string" || typeof info.activeSheet !== "string" || info.protocolVersion !== global.RNBridge.protocolVersion ||
            typeof info.sessionId !== "string" || !info.sessionId || typeof info.pageId !== "string" || !info.pageId) {
          throw new Error("Некорректный или несовместимый ответ app.info. Обновите файлы приложения вместе с VBA-модулями.");
        }
        if (state.binding && (state.binding.sessionId !== info.sessionId || state.binding.pageId !== info.pageId)) {
          state.conflict = !!state.model;
          state.revision = null;
        }
        state.binding = { sessionId: info.sessionId, pageId: info.pageId };
        shell.setInfo(info);
        if (info.limits && Number.isSafeInteger(info.limits.maxCells) && info.limits.maxCells > 0) state.maxCells = info.limits.maxCells;
        if (info.limits && Number.isSafeInteger(info.limits.maxMessageChars)) client.setMaxMessageChars(info.limits.maxMessageChars);
        if (info.limits && Number.isSafeInteger(info.limits.maxPendingMessages)) client.setMaxPending(info.limits.maxPendingMessages);
        if (info.limits && Number.isSafeInteger(info.limits.maxRequestsPerPage)) client.setMaxRequestsPerPage(info.limits.maxRequestsPerPage);
        state.readable = !!info.capabilities && info.capabilities.read === true;
        state.rangeRevision = !!info.capabilities && info.capabilities.rangeRevision === true;
        const reply = state.readable ? await client.request("excel.sheets", {}) : { sheets: [] };
        if (!reply || !Array.isArray(reply.sheets) || (state.readable && reply.sheets.length === 0)) throw new Error("В книге нет доступных листов.");
        const previous = ui.sheet.value;
        ui.sheet.replaceChildren();
        for (const sheet of reply.sheets) {
          if (!sheet || typeof sheet.name !== "string") throw new Error("Некорректный список листов.");
          const option = document.createElement("option");
          option.value = sheet.name;
          option.textContent = sheet.name + (sheet.visible ? "" : " · скрыт") + (sheet.protected ? " · защищён" : "");
          ui.sheet.append(option);
        }
        ui.sheet.value = reply.sheets.some(function (sheet) { return sheet.name === previous; }) ? previous : info.activeSheet;
        state.connected = true;
        state.writable = !!info.capabilities && info.capabilities.write === true;
        ui.workbook.textContent = info.workbook || "—";
        ui.version.textContent = String(info.version || "");
        ui.limit.textContent = state.maxCells.toLocaleString("ru-RU");
        ui.dateSystem.textContent = String(info.dateSystem || "—");
        ui.status.className = "status connected";
        ui.status.textContent = "Excel подключён";
        message("success", !state.readable ? "Приложение подключено. Чтение книги отключено хостом." : state.writable ? "Связь установлена. Выберите диапазон и загрузите данные." :
          "Связь установлена. Запись отключена настройками или доступом к книге; данные можно загрузить.");
        log("success", "Подключено: " + info.workbook);
      } catch (error) {
        state.connected = false;
        ui.status.className = "status error";
        ui.status.textContent = "Нет подключения";
        message("error", error.message, error.code);
        log("error", error.message);
      } finally { setBusy(false); }
    }

    async function loadRange() {
      if (state.busy || !state.connected || !state.readable) return;
      setBusy(true);
      try {
        if (state.model && state.model.isDirty() && !state.uncertainWrite && !(await shell.confirmDiscard())) return;
        const selected = target();
        const result = await client.request("excel.readRange", { sheet: selected.sheet, address: selected.address });
        applySnapshot(result, selected);
        state.pageRow = 0; state.pageColumn = 0;
        ui.address.value = selected.address;
        renderGrid();
        message("success", "Загружено " + selected.cells.toLocaleString("ru-RU") + " ячеек. Измените значения в таблице и нажмите «Записать».");
        log("success", "Прочитано: " + selected.sheet + "!" + selected.address);
      } catch (error) { message("error", error.message, error.code); log("error", error.message); }
      finally { setBusy(false); }
    }

    async function saveRange() {
      if (state.busy || !state.connected || !state.model || !state.model.isDirty() || !matchesLoaded() || !state.writable || state.uncertainWrite || state.conflict) return;
      setBusy(true);
      let sent = false;
      let acknowledged = false;
      try {
        const values = state.model.values();
        const selected = state.loaded;
        const parameters = { sheet: selected.sheet, address: selected.address, values: values };
        if (state.rangeRevision) parameters.expectedRevision = state.revision;
        sent = true;
        const result = await client.request("excel.writeRange", parameters);
        if (!result || result.sheet !== selected.sheet || parseAddress(result.address, state.maxCells).address !== selected.address ||
            result.writtenRows !== selected.rows || result.writtenColumns !== selected.columns || result.verified !== true) {
          throw new Error("Ответ не подтверждает проверенную запись ожидаемого диапазона. Перечитайте данные.");
        }
        acknowledged = true;
        // Display values actually held by Excel, not just the outbound request.
        const snapshot = await client.request("excel.readRange", {
          sheet: selected.sheet, address: selected.address
        });
        applySnapshot(snapshot, selected);
        renderGrid();
        message("success", "Записано и перечитано: «" + selected.sheet + "»!" + selected.address + ". В таблице фактические значения Excel.");
        log("success", "Запись проверена: " + selected.sheet + "!" + selected.address);
      } catch (error) {
        if (error.code === "CONFLICT") {
          state.conflict = true;
          message("error", "Диапазон изменился после загрузки. Черновик сохранён. Перечитайте диапазон перед записью.", error.code);
          log("error", "Конфликт записи");
          return;
        }
        if (sent) state.uncertainWrite = true;
        const prefix = acknowledged ? "Запись подтверждена хостом, но последующее чтение не удалось. " : "";
        message("error", prefix + error.message + (sent ? " Редактор сохранён. Перечитайте диапазон перед следующей записью." : ""), error.code);
        log("error", acknowledged ? "Записано; чтение: " + error.message : "Запись: " + error.message);
      } finally { setBusy(false); }
    }

    async function useSelection() {
      if (state.busy || !state.connected || !state.readable) return;
      setBusy(true);
      try {
        const result = await client.request("excel.selection", {});
        if (!result || result.available !== true) throw new Error("Выделите один диапазон в связанной книге или задайте адрес вручную.");
        const selected = parseAddress(result.address, state.maxCells);
        ui.sheet.value = result.sheet;
        ui.address.value = selected.address;
        message("info", "Выбран диапазон «" + result.sheet + "»!" + selected.address + ". Нажмите «Загрузить».");
      } catch (error) { message("error", error.message, error.code); }
      finally { setBusy(false); }
    }

    function changePage(rowDelta, columnDelta) {
      if (state.busy || !state.model) return;
      state.pageRow = Math.max(0, Math.min(state.pageRow + rowDelta, Math.floor((state.model.rows - 1) / PAGE_ROWS) * PAGE_ROWS));
      state.pageColumn = Math.max(0, Math.min(state.pageColumn + columnDelta, Math.floor((state.model.columns - 1) / PAGE_COLUMNS) * PAGE_COLUMNS));
      renderGrid(); refresh();
    }
    byId("prev-rows").addEventListener("click", function () { changePage(-PAGE_ROWS, 0); });
    byId("next-rows").addEventListener("click", function () { changePage(PAGE_ROWS, 0); });
    byId("prev-columns").addEventListener("click", function () { changePage(0, -PAGE_COLUMNS); });
    byId("next-columns").addEventListener("click", function () { changePage(0, PAGE_COLUMNS); });
    ui.connect.addEventListener("click", connect);
    ui.read.addEventListener("click", loadRange);
    ui.write.addEventListener("click", saveRange);
    ui.selection.addEventListener("click", useSelection);
    ui.address.addEventListener("input", refresh);
    ui.sheet.addEventListener("change", refresh);
    global.addEventListener("pagehide", function () { client.dispose(); }, { once: true });
    ui.address.addEventListener("keydown", function (event) {
      if (event.key === "Enter" && !ui.read.disabled) { event.preventDefault(); loadRange(); }
    });
    document.addEventListener("keydown", function (event) {
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "s") {
        event.preventDefault(); if (!ui.write.disabled) saveRange();
      }
    });
    refresh();
    // Initiate the handshake; host.ready may have happened before JS loaded.
    connect();
  }

  global.RNAApp = Object.freeze({ createRpcClient: createRpcClient, parseAddress: parseAddress,
    validateMatrix: validateMatrix, parseCellInput: parseCellInput, formatCellInput: formatCellInput,
    createTableModel: createTableModel, validateReadResult: validateReadResult, columnName: columnName, mount: mount });

  if (typeof document !== "undefined") {
    if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", function () { mount(document); }, { once: true });
    else mount(document);
  }
})(typeof window !== "undefined" ? window : globalThis);
