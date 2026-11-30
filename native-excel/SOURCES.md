# Первичные источники

Дата сверки: 30 ноября 2026 года. Использованы оригинальные заголовки SDK и документация Microsoft; сторонние host-библиотеки в проект не добавлялись.

## WebView2 SDK: точный бинарный контракт

При подготовке прочитаны файлы `build/native/include/WebView2.h` из официального Microsoft.Web.WebView2 NuGet:

| Пакет | Для чего использован | SHA-256 заголовка |
|---|---|---|
| [1.0.864.35](https://www.nuget.org/packages/Microsoft.Web.WebView2/1.0.864.35) | Базовые Environment, Controller, Core, Core3, settings, callbacks/event args | `11e7d21c40515470ec2d8a1fb2a82240c3b9536cba3b6b587a83cd4b688ca92f` |
| [1.0.902.49](https://www.nuget.org/packages/Microsoft.Web.WebView2/1.0.902.49) | Core4 и DownloadStarting для отмены скачиваний | `b7942ae85d715aa4ca17f42e46e8f328cdd9d5650f2b8937cec7a7f2d78d7dde` |

`qa/expected_api.json` фиксирует используемые IID, порядок методов C-vtable, сигнатуры и значения enum. `qa/check_abi.py` умеет независимо разобрать C-vtable из этих заголовков и сравнить их с записанным контрактом и `RN_Core_WebViewAbi.bas`.

SDK-версия, версия конкретного Loader и версия установленного Runtime — разные значения. В коде проверяется наличие нужных интерфейсов Runtime через QueryInterface; номер managed-сборки для этого не используется.

## Microsoft WebView2

- [Threading model](https://learn.microsoft.com/en-us/microsoft-edge/webview2/concepts/threading-model) — STA, UI message pump, события на том же потоке, запрет вложенных модальных циклов из callbacks.
- [Distribution](https://learn.microsoft.com/en-us/microsoft-edge/webview2/concepts/distribution) — Runtime, Evergreen/Fixed Version, отличие от Edge Stable и DLL Loader.
- [Native globals](https://learn.microsoft.com/en-us/microsoft-edge/webview2/reference/win32/webview2-idl) — exports создания Environment и определения версии Runtime.
- [Environment](https://learn.microsoft.com/en-us/microsoft-edge/webview2/reference/win32/icorewebview2environment) — создание Controller для HWND.
- [Controller](https://learn.microsoft.com/en-us/microsoft-edge/webview2/reference/win32/icorewebview2controller) — Bounds, focus, CoreWebView2 и Close.
- [Core](https://learn.microsoft.com/en-us/microsoft-edge/webview2/reference/win32/icorewebview2) — навигация, JSON messages и события.
- [Core3](https://learn.microsoft.com/en-us/microsoft-edge/webview2/reference/win32/icorewebview2_3) — virtual host mapping локальной папки.
- [Core4](https://learn.microsoft.com/en-us/microsoft-edge/webview2/reference/win32/icorewebview2_4) — DownloadStarting.
- [Working with local content](https://learn.microsoft.com/en-us/microsoft-edge/webview2/concepts/working-with-local-content) — local content и virtual host mapping.
- [Navigation events](https://learn.microsoft.com/en-us/microsoft-edge/webview2/concepts/navigation-events) — перекрывающиеся навигации и сопоставление через NavigationId.
- [Security recommendations](https://learn.microsoft.com/en-us/microsoft-edge/webview2/concepts/security) — проверка источника и ограничения доступа native host.
- [WebMessageReceivedEventArgs](https://learn.microsoft.com/en-us/microsoft-edge/webview2/reference/win32/icorewebview2webmessagereceivedeventargs) — Source и WebMessageAsJson.

## Windows ABI и VBA

- [x64 calling convention](https://learn.microsoft.com/en-us/cpp/build/x64-calling-convention) — аргументы, структуры и 16-byte aligned temporary storage. В ветке x64 `RECT` — 16-byte aggregate, передаваемый через выровненный буфер. В ветке x86 та же структура передаётся по значению через четыре 32-битных слова стека.
- [DispCallFunc](https://learn.microsoft.com/en-us/windows/win32/api/oleauto/nf-oleauto-dispcallfunc) — вызов функции/метода через адрес и описание аргументов.
- [VariantCopyInd](https://learn.microsoft.com/en-us/windows/win32/api/oleauto/nf-oleauto-variantcopyind) — получение значения Variant без оставшегося VT_BYREF.
- [VBA AddressOf](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/addressof-operator) — адрес процедуры стандартного модуля для callback.
- [Invalid ParamArray use](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/invalid-paramarray-use) — недопустимая передача ParamArray как обычного ByRef-массива; вызовы используют промежуточный Variant.
- [IUnknown](https://learn.microsoft.com/en-us/windows/win32/api/unknwn/nn-unknwn-iunknown) — QueryInterface и подсчёт ссылок.
- [GetModuleHandleExW](https://learn.microsoft.com/en-us/windows/win32/api/libloaderapi/nf-libloaderapi-getmodulehandleexw) — PIN/FROM_ADDRESS для времени жизни DLL.

Ручной native host в VBA — собственная реализация на этих API. Документация WebView2 не означает, что Microsoft предоставляет готовый поддерживаемый VBA-контрол или гарантирует работу вручную построенных VBA vtable.

## Excel и JsonConverter

- [Range.Value2](https://learn.microsoft.com/en-us/office/vba/api/excel.range.value2) — чтение/запись значений, даты и Currency не возвращаются как отдельные VBA типы Value.
- [Worksheet input interpretation](https://learn.microsoft.com/en-us/office/client-developer/excel/excel-worksheet-and-expression-evaluation) — интерпретация текста/формул и текстовый префикс.
- [VBA-JSON, исходный JsonConverter.bas](https://github.com/VBA-tools/VBA-JSON/blob/master/JsonConverter.bas) — проверены особенности UseDoubleForLargeNumbers, LF/CRLF и двумерных массивов; blob SHA при сверке: `876b86501bb113dc35d18d0b6441fbded2bf9fc8`.

Ваш `JsonConverter.bas` не был предоставлен для исполнения, поэтому совместимость дополнительно проверяется `RN_JsonSelfCheck` на вашей машине. Модуль стороннего проекта в комплект не скопирован. Адаптер временно устанавливает нужную опцию конвертера и восстанавливает её; эквивалентный escape `\u000a` сохраняет LF при варианте парсера, где `\n` преобразуется в CRLF.

Гарантии о фактическом `Value2` и сбоях конкретной версии Excel требуют выполнения проверок из `VALIDATION.md`.

## Репозиторий RNAssistant

Архитектурные части исследованы в [Mutagrey/RNAssistant, commit 8643844a34d99967c566a0e5d7124586041f29cd](https://github.com/Mutagrey/RNAssistant/tree/8643844a34d99967c566a0e5d7124586041f29cd). Это адресованный обзор границ host/bridge/UI и жизненного цикла, а не аудит каждой подсистемы большого проекта.

Идеи каталога команд, привязки к книге, доверенного документа, прав приложения и визуальной оболочки с точными ссылками на исходные файлы перечислены в `ARCHITECTURE_REVIEW.md`. Бинарные пакеты RNAssistant и сторонние web-библиотеки из него в этот архив не переносились.
