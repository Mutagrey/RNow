"""Source-level checks. These do not execute VBA or simulate the Excel message loop."""
import hashlib
import re
import sys
from pathlib import Path
ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "tools"))
from sync import product_version, read_json, sync
from check_abi import vba_code

sync()
for folder in ["web", "config", "tests/static"]:
    for file in (ROOT / folder).rglob("*.json"):
        read_json(file)
modules = {}
for tree in ["native", "tests/windows"]:
    for file in sorted((ROOT / tree).rglob("*")):
        if file.suffix not in (".bas", ".cls"):
            continue
        source = file.read_text(encoding="ascii")
        assert file.stem not in modules and f'Attribute VB_Name = "{file.stem}"' in source, file
        assert re.fullmatch(r"RN_(Core|Config|Excel|App|Test)_\w+", file.stem) and len(file.stem) <= 31, file
        modules[file.stem] = source
        if file.parent.name in ("core", "config", "apps"):
            code = vba_code(source)
            assert not re.search(r"\b(?:ThisWorkbook|ActiveWorkbook|Application\.|Excel\.|RN_Excel_\w+|XlEnableCancelKey)\b", code, re.I), file
host, window = modules["RN_Core_Host"], modules["RN_Core_Window"]
def sub(source, name):
    return re.search(rf"\bSub {name}\(.*?^End Sub$", source, re.M | re.S).group()
assert 'RN_CALG_SHA_256 As Long = 32780' in modules['RN_Core_Hash']
assert 'AR_CryptCreateHash(provider, RN_CALG_SHA_256,' in modules['RN_Core_Hash']
assert hashlib.sha256("RNow".encode("utf-16le")).hexdigest() in modules["RN_Test_Native"]
assert re.search(r'Alias "InvalidateRect"[^\n]*ByVal bErase As Long\)', window)
assert 'Alias "EnableWindow"' not in window and "EnableCancelKey" not in modules["RN_Excel_Entry"]
assert "NW_DispatchOne" not in sub(host, "HostStart") + sub(host, "HostTick")
assert "For n = 1 To 8" in sub(host, "HostTick") and "NW_StartCleanupTimer" not in sub(host, "HostStart")
assert "Application.OnTime" in modules["RN_Excel_Scheduler"] and 'result.Add "hostMode", "modeless"' in modules["RN_Excel_Bridge"]
events = (ROOT / "native/adapters/excel/ThisWorkbook_events.txt").read_text()
for name in re.findall(r"\bRN_[A-Za-z_]+", events):
    assert any(f"Sub {name}(" in s for s in modules.values()), name
catalog = read_json("config/bridge.json")
dispatch = modules["RN_Excel_Bridge"].split('Select Case CLng(command.Item("handler"))')[2].split("End Select")[0]
handlers = {name for line in re.findall(r"^\s*Case (RN_CMD_[^:\n]+)", dispatch, re.M)
            for name in re.findall(r"RN_CMD_([A-Z_]+)", line)}
assert handlers == {op["handler"] for op in catalog["operations"]}, handlers
assert f'const PROTOCOL_VERSION = {catalog["version"]};' in (ROOT / "web/core/bridge.js").read_text()
matrix = {v["id"]: v["status"] for v in read_json("config/hosts.json")["hosts"]}
assert set(matrix) == {"excel", "word", "powerpoint", "outlook-classic", "access"}
print(f"PASS RNow {product_version()} / {len(modules)} VBA module names, adapter boundary, modeless source, SHA-256 literal, bErase and JSON catalogs.")
