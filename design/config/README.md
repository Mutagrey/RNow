# Native JSON-конфигурация

Единственная реализация находится в `../../native-excel/vba/RN_Config_Settings.bas`; самопроверка — `RN_Test_Config.bas`.

Настоящий конфиг: `../../native-excel/host.json`. Проверка структуры поставки: `../../native-excel/qa/verify_config.py`.

Все launchers загружают проверенный snapshot до доступа к настройкам. `RN_SettingsLoad(baseDirectory)` и `RN_SettingsReset()` запрещены при работающем host. Изменение snapshot происходит только после полной проверки.

Запуск Windows-макроса `RN_ConfigSelfCheck` здесь не выполнялся. Успешный ожидаемый результат: PASS 10, FAIL 0; реальный результат нужно получить в Excel.
