# Разработка приложений для RN WebShell

## 1. Обычный рабочий цикл

После первого запуска VBA-хост меняется редко. HTML/CSS/JS находятся в выбранной папке и редактируются обычным редактором. Для просмотра изменений закройте и снова откройте native-окно. Не меняйте VBA, пока у Windows остаются адреса его callback.

Для приложения рядом с документом создайте `webapp` в папке сохранённой книги, скопируйте туда комплектные файлы, измените `app.json` и запустите `RN_ShowWorkbookApp`. Для иной папки используйте `RN_OpenAppFolder`. При этих двух способах запись выключена, пока в `host.json` не задано `permissions.allowProjectWrite: true`; manifest должен дополнительно запросить `excel.write`.

Default workbench можно установить в LocalAppData через `RN_InstallLocalApp`. Этот макрос копирует шесть известных файлов примера и отказывается перезаписывать существующую папку. Для собственного многофайлового приложения копируйте папку обычным способом; динамический установщик плагинов в эту версию не входит.

## 2. Минимальное приложение

Для собственного интерфейса достаточно своего `index.html`, `app.js`, `app.json` и копии общего `bridge.js`. `shell.js`/`app.css` нужны, если вы сохраняете комплектную визуальную оболочку. Не подменяйте DLL или модули VBA для каждого приложения.

Пример `app.json` только для чтения:

```json
{
  "id": "report-viewer",
  "name": "Просмотр отчёта",
  "hostApi": 1,
  "entry": "index.html",
  "permissions": ["excel.read"]
}
```

Пример `index.html`:

```html
<!doctype html>
<html lang="ru">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <meta http-equiv="Content-Security-Policy"
        content="default-src 'none'; script-src 'self'; style-src 'self'; img-src 'self' data:; connect-src 'none'; object-src 'none'; frame-src 'none'; base-uri 'none'; form-action 'none'">
  <title>Просмотр отчёта</title>
  <script src="bridge.js" defer></script>
  <script src="app.js" defer></script>
</head>
<body>
  <h1>Значения A1:B3</h1>
  <pre id="result">Подключаемся…</pre>
</body>
</html>
```

Пример `app.js`:

```js
"use strict";
const host = RNBridge.createClient(window.chrome && window.chrome.webview);
const output = document.getElementById("result");

async function start() {
  const info = await host.request("app.info", {});
  if (info.protocolVersion !== 1 || !info.sessionId || !info.pageId) {
    throw new Error("Несовместимый host API");
  }
  if (!info.capabilities.read) throw new Error("Чтение книги не разрешено");

  host.setMaxMessageChars(info.limits.maxMessageChars);
  host.setMaxPending(info.limits.maxPendingMessages);
  host.setMaxRequestsPerPage(info.limits.maxRequestsPerPage);
  const range = await host.request("excel.readRange", {
    sheet: info.activeSheet,
    address: "A1:B3"
  });
  output.textContent = JSON.stringify(range.values, null, 2);
}

window.addEventListener("pagehide", () => host.dispose(), { once: true });
start().catch(error => {
  output.textContent = (error.code || "ERROR") + ": " + error.message;
});
```

Вызов `app.info` обязателен до работы с книгой: клиент получает `sessionId` и `pageId` и сам добавляет их в следующие сообщения. `bridge.js` не выполняет автоматический handshake, не создаёт UI и не повторяет запросы при ошибке.

> Политика CSP относится к вашему HTML. Это не системный сетевой экран и не обещание полной изоляции произвольного стороннего приложения.

## 3. Формат протокола v1

Запрос передаётся объектом через `chrome.webview.postMessage`:

```json
{
  "v": 1,
  "id": "client-123-2",
  "method": "excel.readRange",
  "sessionId": "получено из app.info",
  "pageId": "получено из app.info",
  "params": {"sheet": "Лист1", "address": "A1:B2"}
}
```

У `app.info` session/page ID не требуются. Успех и ошибка имеют одинаковый ID:

```json
{"v":1,"id":"client-123-2","ok":true,"result":{"sheet":"Лист1","address":"A1:B2","rows":2,"columns":2,"values":[["Текст",42],[true,null]]}}
```

```json
{"v":1,"id":"client-123-2","ok":false,"error":{"code":"INVALID_ADDRESS","message":"..."}}
```

`id` — непустая строка до 128 символов, `method` — до 80, `params` — объект. Версия протокола — число. Не используйте session/page ID как доказательство безопасности недоверенного кода: они предотвращают путаницу сеансов и страниц, но доступны самому доверенному приложению.

Host помечает принятый ID до исполнения команды. Он не выполняет такой ID повторно и не удаляет старые ID до смены страницы. Это предотвращает повторную обработку в текущем сеансе; не обеспечивает транзакции или exactly-once между перезапусками. Чтобы выполнить новое действие, создайте новый запрос после проверки фактического состояния.

## 4. Команды

| Метод | Параметры | Результат |
|---|---|---|
| `app.info` | `{}` | Версия API/host, session/page ID, книга, активный лист, архитектура, режим окна, app/source/root/profile, права, лимиты, каталог |
| `host.commands` | `{}` | `commands`: имя, permission, mutates, cancellable |
| `excel.sheets` | `{}` | `sheets`: name, visible, protected |
| `excel.selection` | `{}` | available и описание прямоугольника либо reason |
| `excel.readRange` | `{sheet, address}` | sheet, address, rows, columns, values |
| `excel.writeRange` | `{sheet, address, values}` | sheet, address, writtenRows, writtenColumns, verified |

Каталог перечисляет реализованные операции, включая те, для которых текущему приложению не выдано право. Фактические права нужно читать из `capabilities` и учитывать ошибки host. Все текущие операции `cancellable:false`: timeout JavaScript не отменяет Excel.

`values` всегда двумерный массив, в том числе для одной ячейки: `[[42]]`. Допустимы строки, конечные числа, Boolean и null. `null` очищает содержимое; `""` может вернуться как пустая ячейка. Значения ошибок Excel не выдаются как успешная матрица. Даты — числовые значения `Value2`; `dateSystem` содержит `1900` или `1904`.

Только конечный A1-прямоугольник, например `A1`, `A1:C20`, с явным именем листа этой книги. Имена диапазонов, `A:A`, `1:1`, внешний адрес книги, union и 3D-ссылки не разрешены. API не читает форматирование и не предоставляет исполнение формул.

## 5. Запись и восстановление после ошибки

Перед записью проверяются права, открытая книга, диапазон и матрица. Отключаются Excel events, выполняется `Range.Value2`, затем проверяются фактические значения и отсутствие формул. Прежний `EnableEvents` восстанавливается и при ошибке. Успех содержит `verified:true` только после сверки.

На стороне UI ещё раз прочитайте тот же диапазон и покажите фактический результат. Если чтение после подтверждённой записи не удалось, не сообщайте, что запись отменена: это другой этап. Комплектный редактор различает такие состояния.

`TIMEOUT`, `WRITE_UNCERTAIN`, `WRITE_VERIFICATION_FAILED` или повреждённый ответ записи требуют чтения фактического диапазона. Отправленный запрос мог изменить данные. Не повторяйте запись автоматически, даже с новым ID. Не пытайтесь отменить её закрытием страницы. Rollback и отмена уже начатого Excel API здесь не реализованы.

Идентификаторы с ведущими нулями и длинные числа передавайте строками. Даже допустимое число JavaScript может быть округлено Excel. Проверка после записи помогает увидеть расхождение, но не возвращает старое значение. Для ключей и артикулов используйте текстовые типы.

## 6. Добавление операции Excel

Менять ABI, `RN_Core_Host` и `bridge.js` для обычной новой команды не нужно. Добавьте описание в `RN_Excel_Commands` и обработчик в `RN_Excel_Bridge`; проверьте параметры до обращения к книге.

Например, диагностическая операция `demo.echo` без доступа к Excel. В `RN_Excel_Commands`:

```vb
Public Const RN_CMD_ECHO As Long = 100
```

В функции `RN_Commands`, перед `Set RN_Commands = result`:

```vb
AddCommand result, "demo.echo", RN_CMD_ECHO, "", False
```

В `RN_Excel_Bridge.Handle`, внутри `Select Case` перед `Case Else`:

```vb
Case RN_CMD_ECHO
    Set result = JsonObject()
    result.Add "text", RequireString(parameters, "text", 2000)
```

Из JS после handshake:

```js
const result = await host.request("demo.echo", { text: "Привет" });
```

Для новой операции чтения используйте `"excel.read"`, для записи — `"excel.write"` и `mutates=True`. **Флаг mutates пока описательный**: новый обработчик записи обязан сам корректно классифицировать ошибку после изменения данных, восстановить временно изменённые Excel settings и сформировать проверенный результат. Не делайте универсальный `Application.Run(params.name)` или `CallByName` по полям сообщения.

`CheckAccess` проверяет, что связанная книга остаётся открытой. Используйте `mBook`/`ResolveRange`, а не повторный `ActiveWorkbook`. Метод должен либо возвращать структурированные данные, либо явный код ошибки через `BridgeFail`.

## 7. Расширение интерфейса

В комплекте три отдельных уровня:

- `bridge.js`: корреляция запросов, лимиты, timeout/dispose, session/page ID и наблюдение за метаданными.
- `shell.js`: тема, навигация, контекст, инспектор, история RPC, диагностический экран, подтверждение замены правок.
- `app.js`: модель и редактор диапазона, валидация значений и действия чтения/записи.

Новый раздел добавляйте в `index.html`, регистрируйте в навигации `shell.js`, а прикладные действия держите в отдельном JS-модуле. Для нескольких экранов сохраняйте модель вне DOM, освобождайте обработчики при уничтожении представления и используйте один клиент bridge на страницу. Текущий `shell.js` рассчитан на комплектную разметку; это понятная заготовка, а не универсальный компонентный фреймворк.

Изображения, CSS и локальные JS можно подключать относительными путями из выбранной папки. Markdown остаётся обычным текстом, пока вы сами не реализуете его отображение; Markdown-renderer не встроен. Для собственного чтения локальных JSON/MD через `fetch` потребуется осознанно разрешить `connect-src 'self'` в политике страницы: комплектная политика использует `connect-src 'none'`.

Кэш браузера и обновление ресурсов не являются системой hot reload. Для предсказуемого обновления при разработке закройте/откройте окно; при изменениях с тем же URL и сохранённым профилем используйте DevTools с отключённым кэшем либо версионирование URL ресурсов. Переименование папки создаёт другую идентичность приложения, поэтому это не основной способ обновления.

## 8. Локальные данные и ограничения папок

Локальная папка отображается на виртуальный HTTPS-host вида `https://app-<ключ>.rnwebshell.example`. Для работы приложения сервер, порт и TLS-сертификат не создаются. Раздельные профили и origin разделяют localStorage разных корневых папок. Источник проверяется по точному entry-пути; query/hash разрешены.

Папка рассматривается как доверенный исходный код. `RN_PathInside` проверяет строковую нормализацию и границу каталога; он не разрешает junction/symlink и не ограничивает файловую систему на уровне ОС. Host не содержит общего API чтения/записи произвольных файлов. Добавляйте такой API лишь под конкретную задачу с отдельными проверками, если он понадобится.

На целевой машине достаточно Excel, разрешённых исходных модулей, вашего JsonConverter, оригинального Loader и Runtime. Python/Node и SDK-заголовки нужны только для повторения необязательных проверок исходников из `qa`.
