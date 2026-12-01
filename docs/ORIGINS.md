# Происхождение RNow

Исходный архив `RNOfficePlatform_Foundation_0.1.zip` содержал 63 файла. SHA-256 архива — `399ed206f3c8262db88750d25726411741062781a43d75960d65f24036f22fcf`. Обе исходные ведомости контрольных сумм сверены. Распакованный комплект сохранён первым коммитом `925375dc890e3d7ce310d5a841109c58b1b80c74`; старые инструкции и демонстрационные контракты доступны через `git show <commit>:<путь>`.

В Foundation существовали модальный VBA/Excel-хост, статический ABI-оракул, редактор Excel и реестр JS-пакетов. Главный интерфейс рабочей среды был макетом. Файловая служба, независимые Office-адаптеры и общее хранилище описывались в проектных документах. В native был литерал версии `1.2.0-foundation`, в имени поставки — `0.1`, в manifest приложения — `1.1.0`. У RNow собственная линия версий продукта, а приложение сохраняет отдельный SemVer.

## Донор

Изучено дерево `Mutagrey/RNAssistant` на commit `8643844a34d99967c566a0e5d7124586041f29cd`. Файлы прочитаны из Git-объектов этой ревизии. [Дерево донора](https://github.com/Mutagrey/RNAssistant/tree/8643844a34d99967c566a0e5d7124586041f29cd)

| Исходник донора | Перенос в RNow и зависимости |
|---|---|
| `web/js/app-core.js`, blob `2ad70e1e3b3df90d20de64fe36fa84b7b8b7e039` | Код `acceptBridgeContract` и `takeBridgePending` адаптирован в `web/core/bridge.js` как `acceptCommands` и `takePending`. Вместо глобального состояния донора используются Map клиента, таймер и AbortSignal. Клиент v1 проверяет поля собственного каталога. [Исходник](https://github.com/Mutagrey/RNAssistant/blob/8643844a34d99967c566a0e5d7124586041f29cd/web/js/app-core.js) |
| `BridgeOperationCatalog.cs` | Принцип объявляемых операций. Данные каталога RNow находятся в JSON, обработчик отдельно проверяет права в VBA. [Исходник](https://github.com/Mutagrey/RNAssistant/blob/8643844a34d99967c566a0e5d7124586041f29cd/src/RNAssistant.Office/Contracts/BridgeOperationCatalog.cs) |
| `ExcelDocumentSession.cs`, `WebViewSecurityPolicy.cs` | Постоянная ссылка на документ, исполнение на STA, проверка origin. В RNow это самостоятельный VBA-код. [Привязка книги](https://github.com/Mutagrey/RNAssistant/blob/8643844a34d99967c566a0e5d7124586041f29cd/src/RNAssistant.OfficeHosts/Excel/ExcelDocumentSession.cs) · [Политика WebView](https://github.com/Mutagrey/RNAssistant/blob/8643844a34d99967c566a0e5d7124586041f29cd/src/RNAssistant.Office/WebView/WebViewSecurityPolicy.cs) |

ABI-оракул Foundation описывает заголовки WebView2 SDK 1.0.864.35 и 1.0.902.49. Факты и исходные SHA сохранены в `tests/static/expected_api.json`. Текущая статическая проверка сверяет с этим оракулом. В поставку перенесены только отдельно выбранные браузерные библиотеки из таблицы ниже.

Для SHA-256 CryptoAPI ожидает ALG_ID 0x0000800C. RNow передаёт именованную Long-константу `RN_CALG_SHA_256 = 32780` и проверяет известный хеш UTF-16LE в Windows self-check. В объявлении `InvalidateRect` используется имя `bErase`. [ALG_ID](https://learn.microsoft.com/en-us/windows/win32/seccrypto/alg-id) · [InvalidateRect](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-invalidaterect)

JsonConverter.bas отсутствовал и в переданном архиве, и в исследованном дереве донора. Используется существующий конвертер пользователя. Совместимость его API и сериализации проверяет `RN_JsonSelfCheck` на Windows.

| Источник в закреплённом commit | Использование и зависимости |
|---|---|
| `web/vendor-manifest.json`, файлы CodeMirror и `web/licenses/codemirror-5.65.16/LICENSE` | Перенесены CSS, JS и 11 режимов/дополнений с их путями и хешами. HTML mixed использует XML, CSS и JavaScript. [Инвентарь RNow](../web/vendor/catalog.json) |
| `web/js/vendor/sheetjs.source.js`, `pdf-lib.source.js` и соответствующие `web/licenses` | Извлечён JS из инертного контейнера. Для pdf-lib сохранено удаление source-map trailer донора. Standalone UMD содержит standard-fonts, upng, pako и tslib. Для этих сборок внешних runtime-зависимостей нет. [Файлы и хеши](../web/vendor/catalog.json) |
| `web/js/app-text-diff.js` | Перенесены ограниченный алгоритм Myers и DOM-рендерер. Изменено имя глобального объекта. Используется в режиме «Изменения». [Исходник](https://github.com/Mutagrey/RNAssistant/blob/8643844a34d99967c566a0e5d7124586041f29cd/web/js/app-text-diff.js) |
| `web/js/app-html-workspace-preview.js`, `tests/web/resource-data-plane.test.js`, `ResourceReadCursor.cs`, `WorkspaceFileService.StreamWrite.cs` | Использованы принципы одного активного чтения, привязки курсора к ресурсу и возврата ресурсов при закрытии. Транспорт и реализация на VBA/JS написаны для RNow |
| `web/css/app-workspace.css` и исходный `prototypes/workspace/index.html` | Ориентиры для дерева, вкладок, контекстных инструментов и видимого фокуса. CSS и разметка Studio самостоятельные |

Для веб-чата 2 исследованы на том же commit `8643844a34d99967c566a0e5d7124586041f29cd` файлы `web/js/app-attachments.js`, `app-chat-groups.js`, `app-questions.js` и `src/RNAssistant.OfficeHosts/Vba/VbaProjectSupport.cs`. Использованы идеи явного вложения, дерева проекта, форм уточнений и обращения к CodeModule. Реализации RNow самостоятельны. Из ранее перенесённого `web/js/app-text-diff.js` используется форматирование и DOM-рендерер diff. Новых vendor-файлов в этой версии нет. [Дерево донора](https://github.com/Mutagrey/RNAssistant/tree/8643844a34d99967c566a0e5d7124586041f29cd)

В рабочей области использованы принципы компоновки и навигации донора из `web/js/app-dock-workspace.js`, `app-resource-viewer.js` и `app-markdown-graph.js` на том же commit. Дерево источников, JS-панели и адаптер графа написаны для RNow. По прямому выбору vis для графа перенесён только `web/js/vendor/vis-network.source.js` с обеими лицензиями из `web/licenses/vis-network-10.1.2/`. Из инертного контейнера извлечён standalone UMD, сверенный с `embeddedSha256` закреплённого манифеста. Новых внешних runtime-зависимостей у графа нет. [Инвентарь](../web/vendor/catalog.json)

Общая тема оболочки, редактора и чата находится в `web/ui/shell-theme.css`. В неё перенесены используемые значения и правила из `web/css/app-product-tokens.css` и `app-product-components.css` закреплённого RNAssistant. Панель разделов, верхняя и нижняя строки, дерево и вкладки адаптированы по `app-product-navigation.css` и `app-dock-workspace.css`. Пять контуров навигации происходят из `web/js/app-icons.js`. Компоненты используют стандартные CSS и DOM. Пиктограммы типов файлов и компонентов VBA в `web/ui/file-icons.js` нарисованы для RNow. [Оболочка донора](https://github.com/Mutagrey/RNAssistant/blob/8643844a34d99967c566a0e5d7124586041f29cd/web/css/app-product-navigation.css)

Группа значков плагинов под разделителем и кнопка добавления следуют компоновке `pluginRail` и `pluginAdd` из `web/index.html` того же commit. В RNow список строится из активных версий проектов Studio, меню использует браузерный popover. [Разметка RNAssistant](https://github.com/Mutagrey/RNAssistant/blob/8643844a34d99967c566a0e5d7124586041f29cd/web/index.html) · [Панель плагинов донора](https://github.com/Mutagrey/RNAssistant/blob/8643844a34d99967c566a0e5d7124586041f29cd/web/js/app-plugins.js)
