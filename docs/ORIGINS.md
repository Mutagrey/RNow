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

ABI-оракул Foundation описывает заголовки WebView2 SDK 1.0.864.35 и 1.0.902.49. Факты и исходные SHA сохранены в `tests/static/expected_api.json`. Текущая статическая проверка сверяет с этим оракулом. DLL, .NET-пакеты и сторонние JS-библиотеки донора не включены.

Для SHA-256 CryptoAPI ожидает ALG_ID 0x0000800C. RNow передаёт явный VBA Long `&H800C&` и проверяет известный хеш UTF-16LE в Windows self-check. В объявлении `InvalidateRect` используется имя `bErase`. [ALG_ID](https://learn.microsoft.com/en-us/windows/win32/seccrypto/alg-id) · [InvalidateRect](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-invalidaterect)

JsonConverter.bas отсутствовал и в переданном архиве, и в исследованном дереве донора. Используется существующий конвертер пользователя. Совместимость его API и сериализации проверяет `RN_JsonSelfCheck` на Windows.
