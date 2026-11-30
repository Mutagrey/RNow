# Статус проверки комплекта

Дата: 30 ноября 2026.

| Слой | Наблюдаемый результат | Что не подтверждено |
|---|---|---|
| JS package registry и LLM contract | 14 автоматических тестов PASS | Настоящий HTTP, streaming, provider API, native isolation |
| UI prototype | 9 тестов поведения PASS | Отрисовка CSS; Office/файловая система не подключены |
| Excel JS frontend | 17 тестов PASS | Реальная WebView2 интеграция |
| Excel workbench | 6 тестов PASS с подставными DOM/host | Windows Office и CSS rendering |
| Native ABI source | 92 константы и обе x86/x64 ветви проверены статически | Вызовы на Windows и VBA compilation |
| JSON bootstrap source | 16 legacy getters, 7 native constants, schema shipped JSON — PASS | Выполнение JSON loader в VBA |
| Module names/JSON | 16 VBA files соответствуют VB_Name; дубликатов и старых type refs нет; все JSON parse — PASS | Импорт в VBE |

Всего 46 проверок поведения JavaScript. Полный вывод: qa/validation-output.txt.

Код Excel host содержит RN_ConfigSelfCheck с десятью реальными VBA/JSON проверками. Здесь он НЕ выполнялся; ожидаемый PASS 10 / FAIL 0 не является результатом запуска.

Playwright доступен как инструмент разработки, но исполняемый браузер в окружении отсутствует. Поэтому screenshot/CSS проверка макета не выполнена. Браузеры и vendor-компоненты не скачивались.

Native baseline, UI prototype и JS reference registry проверялись отдельно. Их интеграция в полноценную платформу файлов, плагинов и сессий ещё предстоит. Другие Office adapters предусмотрены архитектурно и отмечены planned.

На Windows: native-excel/START_HERE.txt и native-excel/VALIDATION.md. При проблеме достаточно фотографии сообщения и выделенной строки; журналы и выгрузки не требуются.
