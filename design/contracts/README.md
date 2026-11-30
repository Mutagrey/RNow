# Примеры контрактов

JSON в этом каталоге описывает целевые контракты и отмечен exampleOnly. Это не содержимое host.json и не подтверждение реализации перечисленных native APIs.

- host-descriptor: доступные операции и выданные возможности разделены, контекст закреплён native binding.
- plugin: общая package metadata отделена от UI/capability requests.
- platform: настройки JS-ядра, не VBA-процедуры.
- session: долговечное состояние без живых COM references и секретов.
- host-matrix: честный статус каждого адаптера.

Исполняемый пример package manifests — ../modules/llm-packages.json. Настоящий конфиг нынешнего Excel host — ../../native-excel/host.json.
