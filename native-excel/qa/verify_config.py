"""Static distribution checks only; this does not execute or compile VBA."""
from pathlib import Path
import json
import re

HERE = Path(__file__).resolve().parent
SOURCE = (HERE.parent / "vba" / "RN_Config_Settings.bas").read_text(encoding="utf-8")


def unique_object(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise AssertionError(f"Duplicate JSON key in shipped example: {key}")
        result[key] = value
    return result


config = json.loads((HERE.parent / "host.json").read_text(encoding="utf-8"), object_pairs_hook=unique_object)
expected = {
    "root": {"schemaVersion", "webview2", "paths", "window", "permissions", "initializationTimeoutSeconds"},
    "webview2": {"loaderX86", "loaderX64", "runtimeFolder"},
    "paths": {"localApps", "defaultApp", "bundledApp", "documentApp", "profiles", "log"},
    "window": {"title", "width", "height", "devTools"},
    "permissions": {"allowWrite", "allowProjectWrite"},
}
for section, keys in expected.items():
    obj = config if section == "root" else config[section]
    assert type(obj) is dict and set(obj) == keys, section
assert type(config["schemaVersion"]) is int and config["schemaVersion"] == 1
assert type(config["initializationTimeoutSeconds"]) is int and 1 <= config["initializationTimeoutSeconds"] <= 300
for field in ("loaderX86", "loaderX64", "runtimeFolder"):
    assert type(config["webview2"][field]) is str
for field in expected["paths"]:
    assert type(config["paths"][field]) is str
assert type(config["window"]["width"]) is int and 320 <= config["window"]["width"] <= 8192
assert type(config["window"]["height"]) is int and 240 <= config["window"]["height"] <= 8192
assert type(config["window"]["title"]) is str and 1 <= len(config["window"]["title"]) <= 120
assert type(config["window"]["devTools"]) is bool
assert all(type(config["permissions"][field]) is bool for field in expected["permissions"])
assert config["paths"]["localApps"] == r"%LOCALAPPDATA%\RNWebShell\apps"
assert config["paths"]["profiles"] == r"%LOCALAPPDATA%\RNWebShell\profiles"
assert config["paths"]["log"] == r"%LOCALAPPDATA%\RNWebShell\logs\native.log"

getters = {
    "RN_LOADER_PATH_X86": "String", "RN_LOADER_PATH_X64": "String",
    "RN_BROWSER_EXECUTABLE_FOLDER": "String", "RN_LOCAL_APPS_DIRECTORY": "String",
    "RN_DEFAULT_LOCAL_APP": "String", "RN_CONTENT_DIRECTORY": "String",
    "RN_WORKBOOK_APP_DIRECTORY": "String", "RN_USER_DATA_DIRECTORY": "String",
    "RN_LOG_PATH": "String", "RN_WINDOW_TITLE": "String", "RN_WINDOW_WIDTH": "Long",
    "RN_WINDOW_HEIGHT": "Long", "RN_ENABLE_DEVTOOLS": "Boolean", "RN_ALLOW_WRITE": "Boolean",
    "RN_ALLOW_PROJECT_WRITE": "Boolean", "RN_INITIALIZATION_TIMEOUT_SECONDS": "Long",
}
for name, return_type in getters.items():
    assert re.search(rf"^Public Function {name}\(\) As {return_type}$", SOURCE, re.M), name
constants = {
    "RN_PROTOCOL_VERSION": "1", "RN_MAX_MESSAGE_CHARS": "1048576", "RN_MAX_RANGE_CELLS": "10000",
    "RN_MAX_PENDING_MESSAGES": "32", "RN_MAX_QUEUED_CHARS": "4194304", "RN_MAX_REQUESTS_PER_PAGE": "4096",
}
for name, literal in constants.items():
    assert re.search(rf"^Public Const {name} As Long = {literal}$", SOURCE, re.M), name
assert 'Public Const RN_VERSION As String = "1.2.0-foundation"' in SOURCE
assert "ThisWorkbook" not in SOURCE and "ActiveWorkbook" not in SOURCE
assert SOURCE.count("Set mSettings = candidate") == 1
assert SOURCE.index("Set mSettings = candidate") > SOURCE.index('candidate.Add "initializationTimeoutSeconds"')
assert SOURCE.count("If HostIsRunning() Then ConfigFail") == 2
assert "JsonParseRequest(RN_ReadUtf8File(source, 65536))" in SOURCE
assert "#If Win64 Then" in SOURCE
assert SOURCE.isascii(), "VBA import source is deliberately ASCII."

TEST = (HERE.parent / "vba" / "RN_Test_Config.bas").read_text(encoding="utf-8")
assert "RN_SettingsReset" in TEST and "RN_ConfigSelfCheck" in TEST
assert "NV_LoadLoader" not in TEST
assert "Err.Description" in TEST and '"PASS: "' in TEST and '"FAIL: "' in TEST
assert TEST.isascii()
print(f"Static configuration contract: PASS ({len(getters)} legacy getters, {len(constants) + 1} hard constants).")
print("Windows VBA compile/run and RN_ConfigSelfCheck have NOT been executed here.")
