#!/usr/bin/env python3
"""Check VBA WebView2 ABI declarations against an independently recorded SDK oracle.

No compiler, browser, Office, or third-party Python module is needed. This is a
static ABI check, not a Windows runtime test. Microsoft headers are research
inputs and are deliberately NOT distributed with this project.

    python3 tests/static/check_abi.py
    python3 tests/static/check_abi.py --sdk-header 1.0.864.35=/path/to/WebView2.h \
        --sdk-header 1.0.902.49=/path/to/newer/WebView2.h

The optional header check independently parses Microsoft's C vtable declarations
(including inherited entries). It does not infer slots from the VBA source.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import pathlib
import re
import sys


def normalise_c(text: str) -> str:
    text = re.sub(r"/\*.*?\*/", "", text, flags=re.S)
    text = text.replace("_COM_Outptr_", "")
    return " ".join(text.split())


def parse_interface(header: str, name: str) -> dict:
    escaped = re.escape(name)
    iid_match = re.search(
        r'MIDL_INTERFACE\("([0-9A-Fa-f-]+)"\)\s*' + escaped + r"\s*:", header
    )
    vtable_match = re.search(
        r"typedef struct " + escaped + r"Vtbl\s*\{(.*?)\}\s*"
        + escaped + r"Vtbl", header, re.S
    )
    if not iid_match or not vtable_match:
        raise ValueError(f"{name}: IID or C vtable not found")
    table = normalise_c(vtable_match.group(1))
    declarations = re.findall(
        r"\b(HRESULT|ULONG)\s*\(\s*STDMETHODCALLTYPE\s*\*(\w+)\s*\)"
        r"\s*\((.*?)\)\s*;", table
    )
    if [item[1] for item in declarations[:3]] != [
        "QueryInterface", "AddRef", "Release"
    ]:
        raise ValueError(f"{name}: unsupported vtable structure")
    methods = {}
    for slot, (return_type, method, parameters) in enumerate(declarations):
        params = [normalise_c(p) for p in parameters.split(",")]
        if not re.fullmatch(escaped + r"\s*\*\s*This", params[0]):
            raise ValueError(f"{name}.{method}: unexpected This parameter")
        methods[method] = {
            "slot": slot,
            "x64_byte_offset": slot * 8,
            "x86_byte_offset": slot * 4,
            "return": return_type,
            "parameters_after_this": params[1:],
        }
    return {
        "iid": iid_match.group(1).lower(),
        "method_count": len(methods),
        "methods": methods,
    }


def parse_enum(header: str, enum_name: str) -> dict:
    match = re.search(r"enum\s+" + re.escape(enum_name) + r"\s*\{(.*?)\}",
                      header, re.S)
    if not match:
        raise ValueError(f"{enum_name}: enum not found")
    values = {}
    for part in normalise_c(match.group(1)).split(","):
        if not part.strip():
            continue
        name, expr = [p.strip() for p in part.split("=", 1)]
        expr = expr.strip("() ")
        if re.fullmatch(r"\d+", expr):
            value = int(expr)
        else:
            expression = re.fullmatch(r"(\w+)\s*\+\s*(\d+)", expr)
            if not expression or expression[1] not in values:
                raise ValueError(f"{enum_name}: unsupported expression {expr!r}")
            value = values[expression[1]] + int(expression[2])
        values[name] = value
    return values


def parse_vba_constants(text: str) -> dict:
    constants = {}
    pattern = re.compile(
        r'^\s*Public\s+Const\s+(WV_\w+)\s+As\s+(String|Long)\s*=\s*'
        r'("[^"]*"|-?\d+)\s*(?:\x27.*)?$', re.I | re.M
    )
    for name, kind, raw in pattern.findall(text):
        if name in constants:
            raise ValueError(f"Duplicate VBA constant {name}")
        constants[name] = raw[1:-1] if kind.lower() == "string" else int(raw)
    return constants


def binding_value(manifest: dict, binding: dict):
    kind = binding["kind"]
    if kind == "iid":
        return "{" + manifest["interfaces"][binding["interface"]]["iid"] + "}"
    if kind == "slot":
        return manifest["interfaces"][binding["interface"]]["methods"][
            binding["method"]]["slot"]
    if kind == "enum":
        return manifest["enums"][binding["enum"]]["values"][binding["member"]]
    if kind == "literal":
        return binding["value"]
    raise ValueError(f"Unknown binding kind {kind!r}")


def vba_code(text: str) -> str:
    """Discard strings/comments without mistaking apostrophes inside strings."""
    lines = []
    for line in text.splitlines():
        result = []
        index = 0
        quoted = False
        while index < len(line):
            char = line[index]
            if char == '"':
                if quoted and index + 1 < len(line) and line[index + 1] == '"':
                    result.extend("  ")
                    index += 2
                    continue
                quoted = not quoted
                result.append(" ")
            elif char == "'" and not quoted:
                break
            else:
                result.append(" " if quoted else char)
            index += 1
        lines.append("".join(result))
    return re.sub(r"\s+_\s*\n\s*", " ", "\n".join(lines))


def parenthesised_calls(code: str, name: str):
    """Read comma-separated arguments with nested parentheses already in code."""
    for match in re.finditer(r"\b" + re.escape(name) + r"\s*\(", code, re.I):
        start = match.end()
        cursor = start
        depth = 0
        args = []
        while cursor < len(code):
            char = code[cursor]
            if char == "(":
                depth += 1
            elif char == ")":
                if depth == 0:
                    args.append(code[start:cursor].strip())
                    yield args
                    break
                depth -= 1
            elif char == "," and depth == 0:
                args.append(code[start:cursor].strip())
                start = cursor + 1
            cursor += 1


def compile_branch(text: str, win64: bool) -> str:
    """Select VBA conditional-compilation branches for Windows VBA7 x86/x64.

    This is not a VBA compiler; fail explicitly on unsupported directives.
    """
    flags = {"win64": win64, "vba7": True, "mac": False}
    stack = []
    active = True
    lines = []
    for line in text.splitlines():
        stripped = line.strip()
        match = re.fullmatch(r"#(If|ElseIf)\s+(Not\s+)?(\w+)\s+Then", stripped, re.I)
        if match:
            kind, negate, flag = match.groups()
            if flag.lower() not in flags:
                raise ValueError(f"Unknown conditional flag {flag}")
            value = flags[flag.lower()]
            if negate:
                value = not value
            if kind.lower() == "if":
                stack.append([active, value])
                active = active and value
            else:
                if not stack:
                    raise ValueError("#ElseIf without #If")
                parent, used = stack[-1]
                active = parent and not used and value
                stack[-1][1] = used or value
        elif re.fullmatch(r"#Else", stripped, re.I):
            if not stack:
                raise ValueError("#Else without #If")
            parent, used = stack[-1]
            active = parent and not used
            stack[-1][1] = True
        elif re.fullmatch(r"#End\s+If", stripped, re.I):
            if not stack:
                raise ValueError("#End If without #If")
            active = stack.pop()[0]
        elif stripped.startswith("#"):
            raise ValueError(f"Unsupported conditional directive {stripped!r}")
        elif active:
            lines.append(line)
    if stack:
        raise ValueError("Unclosed conditional compilation block")
    return "\n".join(lines)


def check_direct_call_types(code: str, manifest: dict, filename: str, win64: bool) -> list[str]:
    """Check direct SDK calls with named slots, independently of NV_Call's code.

    Explicit conversions are intentional here: an untyped VBA integer literal
    or Boolean can otherwise choose a 16-bit Automation type for a 32-bit BOOL.
    Generic wrappers using a variable slot are checked by the manual review.
    """
    failures = []
    bindings = {name.lower(): value for name, value in manifest["vba_bindings"].items()}
    for args in parenthesised_calls(code, "NV_Call"):
        if len(args) < 2:
            continue
        binding = bindings.get(args[1].lower())
        if not binding or binding["kind"] != "slot":
            continue
        method = manifest["interfaces"][binding["interface"]]["methods"][binding["method"]]
        expected_params = method["parameters_after_this"]
        if not win64 and expected_params == ["RECT bounds"]:
            # x86 stdcall represents the by-value 16-byte aggregate as four DWORDs.
            expected_params = ["LONG left", "LONG top", "LONG right", "LONG bottom"]
        actual_args = args[2:]
        if len(expected_params) != len(actual_args):
            failures.append(f"{filename}: {args[1]} takes {len(expected_params)} arguments, got {len(actual_args)}")
            continue
        for index, (parameter, actual) in enumerate(zip(expected_params, actual_args), start=1):
            c_type = parameter.removeprefix("const ").split()[0]
            if "*" in parameter or c_type in {"LPCWSTR", "LPWSTR", "PCWSTR", "HWND", "RECT", "EventRegistrationToken"}:
                conversion = "CLngPtr"
            elif c_type in {"BOOL", "HRESULT", "UINT", "INT", "int", "LONG", "ULONG"} or c_type.startswith("COREWEBVIEW2_"):
                conversion = "CLng"
            elif c_type == "double":
                conversion = "CDbl"
            else:
                failures.append(f"{filename}: unclassified SDK argument {parameter!r}")
                continue
            if not re.match(re.escape(conversion) + r"\s*\(", actual, re.I):
                failures.append(f"{filename}: {args[1]} argument {index} must use {conversion} for SDK {parameter}")
    return failures


def check_native_sources(directory: pathlib.Path, manifest: dict, win64: bool) -> list[str]:
    """Guard the ABI for one selected Windows architecture.

    These are targeted source checks, not a general-purpose VBA parser. Pointer
    lifetime and actual argument marshalling still require Windows execution.
    """
    failures = []
    files = sorted(directory.rglob("RN_*.bas")) + sorted(directory.rglob("RN_*.cls"))
    code_by_name = {}
    known_abi = {name.lower() for name in manifest["vba_bindings"]}
    for path in files:
        raw = path.read_bytes()
        if any(byte > 127 for byte in raw):
            failures.append(f"{path.name}: non-ASCII VBA source can change during VBE import")
        code = vba_code(compile_branch(raw.decode("utf-8-sig"), win64))
        code_by_name[path.name] = code
        failures.extend(check_direct_call_types(code, manifest, path.name, win64))
        for name in set(re.findall(r"\bWV_\w+", code, re.I)):
            if name.lower() not in known_abi:
                failures.append(f"{path.name}: undefined WebView2 ABI symbol {name}")
        if re.search(r"\bDeclare\s+(?!PtrSafe\b)(?:Function|Sub)\b", code, re.I):
            failures.append(f"{path.name}: native Declare lacks PtrSafe")
        if re.search(r"\bNV_CopyMemory\s+(?:VarPtr|StrPtr)\s*\(", code, re.I):
            failures.append(f"{path.name}: CopyMemory destination address needs ByVal")
        if re.search(r"\bNV_CopyMemory[^\n]*,\s*(?:VarPtr|StrPtr)\s*\(", code, re.I):
            failures.append(f"{path.name}: CopyMemory source address needs ByVal")
        if re.search(r"\b(?:VirtualAlloc|VirtualProtect|PAGE_EXECUTE_READWRITE)\b", code, re.I):
            failures.append(f"{path.name}: executable-memory code is outside this source edition")

    api = code_by_name.get("RN_Core_NativeApi.bas", "")
    ptr_bytes = 8 if win64 else 4
    if not re.search(r"Const\s+NV_PTR_BYTES\s+As\s+Long\s*=\s*" + str(ptr_bytes), api, re.I):
        failures.append(f"RN_Core_NativeApi.bas: incorrect pointer size for {'x64' if win64 else 'x86'}")
    if not re.search(r"NV_CallPrepared\s*\(instance,\s*CLngPtr\(slot\)\s*\*\s*NV_PTR_BYTES,", api, re.I):
        failures.append("RN_Core_NativeApi.bas: vtable offset must use the process pointer width")
    if not re.search(r"copiedArguments\s*=\s*arguments", api, re.I):
        failures.append("RN_Core_NativeApi.bas: ParamArray must be copied to Variant before forwarding")
    if re.search(r"ByRef\s+arguments\(\)\s+As\s+Variant", api, re.I):
        failures.append("RN_Core_NativeApi.bas: forwarding ParamArray directly as ByRef array is invalid VBA")
    if not win64:
        for name, code in code_by_name.items():
            if re.search(r"\b(?:LongLong|CLngLng)\b", code, re.I):
                failures.append(f"{name}: x86 branch contains a 64-bit-only VBA type/conversion")
    host = code_by_name.get("RN_Core_Host.bas", "")
    if not re.search(r"mEventTokens\([^)]*\)\s+As\s+Currency", host, re.I):
        failures.append("RN_Core_Host.bas: event tokens require raw eight-byte Currency storage on BOTH architectures")
    if re.search(r"CLngPtr\(mEventTokens", host, re.I):
        failures.append("RN_Core_Host.bas: numeric conversion would corrupt raw event-token bits")
    if not re.search(r"NV_RemoveEvent\(", host, re.I):
        failures.append("RN_Core_Host.bas: event removal must use the architecture-specific helper")
    if not re.search(r"NV_SetControllerBounds\s", host, re.I):
        failures.append("RN_Core_Host.bas: bounds must use the architecture-specific helper")

    callbacks = code_by_name.get("RN_Core_Callbacks.bas", "")
    expected_offsets = ({
        "NC_INSTANCE_BYTES": 40, "NC_VTABLE_BYTES": 32, "NC_REFS_OFFSET": 8,
        "NC_KIND_OFFSET": 12, "NC_GENERATION_OFFSET": 16, "NC_IID_OFFSET": 24,
    } if win64 else {
        "NC_INSTANCE_BYTES": 32, "NC_VTABLE_BYTES": 16, "NC_REFS_OFFSET": 4,
        "NC_KIND_OFFSET": 8, "NC_GENERATION_OFFSET": 12, "NC_IID_OFFSET": 16,
    })
    for name, expected in expected_offsets.items():
        match = re.search(r"\bConst\s+" + name + r"\s+As\s+Long\s*=\s*(\d+)",
                          callbacks, re.I)
        if not match or int(match[1]) != expected:
            failures.append(f"RN_Core_Callbacks.bas: {name} must be {expected}")
    for operand in ["zero", "instance"]:
        if not re.search(r"NV_CopyMemory\s+ByVal\s+outputPointer,\s*" + operand + r",\s*NV_PTR_BYTES", callbacks, re.I):
            failures.append("RN_Core_Callbacks.bas: QueryInterface output must copy only process pointer bytes")
    layout = re.search(r"\bType\s+NC_Instance\b(.*?)\bEnd\s+Type\b", callbacks, re.I | re.S)
    expected_fields = [
        ("Vtable", "LongPtr"), ("References", "Long"), ("Kind", "Long"),
        ("Generation", "Long"), ("Padding", "Long"), ("InterfaceId", "NV_GUID"),
    ]
    if not win64:
        expected_fields.remove(("Padding", "Long"))
    fields = re.findall(r"^\s*(\w+)\s+As\s+(\w+)\s*$", layout[1], re.M) if layout else []
    if [(a.lower(), b.lower()) for a, b in fields] != [(a.lower(), b.lower()) for a, b in expected_fields]:
        failures.append("RN_Core_Callbacks.bas: NC_Instance field order/types changed")
    if not re.search(r"LenB\(record\)\s*<>\s*NC_INSTANCE_BYTES", callbacks, re.I):
        failures.append("RN_Core_Callbacks.bas: missing runtime LenB callback-layout check")
    signatures = {
        "NC_QueryInterface": ["LongPtr", "LongPtr", "LongPtr"],
        "NC_AddRef": ["LongPtr"], "NC_Release": ["LongPtr"],
        "NC_InvokeCompletion": ["LongPtr", "Long", "LongPtr"],
        "NC_InvokeEvent": ["LongPtr", "LongPtr", "LongPtr"],
    }
    for name, expected_types in signatures.items():
        match = re.search(r"\bFunction\s+" + name + r"\s*\((.*?)\)\s+As\s+(\w+)",
                          callbacks, re.I | re.S)
        if not match:
            failures.append(f"RN_Core_Callbacks.bas: missing native entry point {name}")
            continue
        declarations = [part.strip() for part in match[1].split(",")]
        actual_types = []
        for declaration in declarations:
            parameter = re.fullmatch(r"ByVal\s+\w+\s+As\s+(\w+)", declaration, re.I)
            actual_types.append(parameter[1].lower() if parameter else "invalid")
        if actual_types != [t.lower() for t in expected_types] or match[2].lower() != "long":
            failures.append(f"RN_Core_Callbacks.bas: incorrect native signature for {name}")
    for slot, name in enumerate(["NC_QueryInterface", "NC_AddRef", "NC_Release", "NC_InvokeCompletion"]):
        if not re.search(r"completed\(" + str(slot) + r"\)\s*=\s*NC_Address\(AddressOf\s+"
                         + name + r"\)", callbacks, re.I):
            failures.append(f"RN_Core_Callbacks.bas: completion vtable slot {slot} must use {name}")
    for slot in range(3):
        if not re.search(r"events\(" + str(slot) + r"\)\s*=\s*completed\(" + str(slot) + r"\)", callbacks, re.I):
            failures.append(f"RN_Core_Callbacks.bas: event IUnknown slot {slot} differs")
    if not re.search(r"events\(3\)\s*=\s*NC_Address\(AddressOf\s+NC_InvokeEvent\)", callbacks, re.I):
        failures.append("RN_Core_Callbacks.bas: event vtable slot 3 must use NC_InvokeEvent")
    if not re.search(r"NC_InvokeCommon\(instance,\s*CLngPtr\(errorCode\),", callbacks, re.I):
        failures.append("RN_Core_Callbacks.bas: completion HRESULT must be explicitly sign-extended")
    window = code_by_name.get("RN_Core_Window.bas", "")
    for name, value in {"NW_WNDCLASS_BYTES": 80 if win64 else 48,
                        "NW_MESSAGE_BYTES": 48 if win64 else 32}.items():
        if not re.search(r"Const\s+" + name + r"\s+As\s+Long\s*=\s*" + str(value), window, re.I):
            failures.append(f"RN_Core_Window.bas: {name} must be {value}")
    bounds = re.search(r"Sub\s+NV_SetControllerBounds\b(.*?)End\s+Sub", api, re.I | re.S)
    if not bounds:
        failures.append("RN_Core_NativeApi.bas: missing bounds ABI helper")
    elif win64 and not re.search(r"And\s+Not\s+CLngPtr\(15\)", bounds[1], re.I):
        failures.append("RN_Core_NativeApi.bas: x64 RECT copy must be 16-byte aligned")
    elif not win64 and not re.search(r"CLng\(rect.Left\),\s*CLng\(rect.Top\),\s*CLng\(rect.Right\),\s*CLng\(rect.Bottom\)", bounds[1], re.I):
        failures.append("RN_Core_NativeApi.bas: x86 RECT must pass four Long fields by value")
    token = re.search(r"Function\s+NV_RemoveEvent\b(.*?)End\s+Function", api, re.I | re.S)
    if not token:
        failures.append("RN_Core_NativeApi.bas: missing token ABI helper")
    elif win64 and not re.search(r"NV_CopyMemory\s+rawToken,\s*token,\s*8", token[1], re.I):
        failures.append("RN_Core_NativeApi.bas: x64 event token requires a bitwise eight-byte copy")
    elif not win64 and not re.search(r"NV_CopyMemory\s+words\(0\),\s*token,\s*8", token[1], re.I):
        failures.append("RN_Core_NativeApi.bas: x86 event token requires both DWORDs")
    return failures


def check(manifest: dict, vba_path: pathlib.Path, sdk_headers: dict) -> list[str]:
    failures = []
    constants = parse_vba_constants(vba_path.read_text(encoding="utf-8-sig"))
    bindings = manifest["vba_bindings"]
    for name, binding in bindings.items():
        expected = binding_value(manifest, binding)
        actual = constants.get(name)
        if isinstance(expected, str) and isinstance(actual, str):
            actual = actual.lower()
            expected = expected.lower()
        if actual != expected:
            failures.append(f"{name}: VBA={actual!r}, SDK oracle={expected!r}")
    for unexpected in sorted(set(constants) - set(bindings)):
        failures.append(f"Untracked ABI constant {unexpected}")

    for version, path in sdk_headers.items():
        if version not in manifest["sdk_sources"]:
            failures.append(f"Untracked SDK version {version}")
            continue
        data = path.read_bytes()
        expected_hash = manifest["sdk_sources"][version]["header_sha256"]
        actual_hash = hashlib.sha256(data).hexdigest()
        if actual_hash != expected_hash:
            failures.append(f"SDK {version}: header SHA256 {actual_hash} != {expected_hash}")
        header = data.decode("utf-8-sig")
        for name, expected_interface in manifest["interfaces"].items():
            if expected_interface["sdk"] != version:
                continue
            try:
                actual_interface = parse_interface(header, name)
            except ValueError as exc:
                failures.append(str(exc))
                continue
            for field in ["iid", "method_count"]:
                if expected_interface[field] != actual_interface[field]:
                    failures.append(f"{name}.{field}: recorded value differs from SDK")
            for method, expected_method in expected_interface["methods"].items():
                if actual_interface["methods"].get(method) != expected_method:
                    failures.append(f"{name}.{method}: slot/signature differs from SDK")
        for enum_name, expected_enum in manifest["enums"].items():
            if expected_enum["sdk"] != version:
                continue
            if parse_enum(header, enum_name) != expected_enum["values"]:
                failures.append(f"{enum_name}: values differ from SDK")
    return failures


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    base = pathlib.Path(__file__).resolve().parent
    parser.add_argument("--manifest", type=pathlib.Path, default=base / "expected_api.json")
    parser.add_argument("--vba", type=pathlib.Path, default=base.parents[1] / "native/core/RN_Core_WebViewAbi.bas")
    parser.add_argument("--source-dir", type=pathlib.Path, default=base.parents[1])
    parser.add_argument("--sdk-header", action="append", default=[],
                        metavar="VERSION=PATH", help="Optional external Microsoft SDK header")
    args = parser.parse_args()
    try:
        manifest = json.loads(args.manifest.read_text(encoding="utf-8"))
        headers = {}
        for entry in args.sdk_header:
            version, separator, path = entry.partition("=")
            if not separator:
                raise ValueError("--sdk-header requires VERSION=PATH")
            if version in headers:
                raise ValueError(f"Duplicate SDK input {version}")
            headers[version] = pathlib.Path(path)
        failures = check(manifest, args.vba, headers)
        for win64 in [False, True]:
            architecture = "x64" if win64 else "x86"
            failures.extend(f"{architecture}: {item}" for item in
                            check_native_sources(args.source_dir, manifest, win64))
    except (OSError, ValueError, KeyError) as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2
    if failures:
        for failure in failures:
            print(f"FAIL: {failure}", file=sys.stderr)
        return 1
    print(f"PASS: {len(manifest['vba_bindings'])} VBA ABI constants match the SDK oracle.")
    print("PASS: referenced ABI symbols, direct native-call argument widths/counts, "
          "callback signatures/vtables/layout guards, PtrSafe, RECT/tokens, and both x86/x64 source branches.")
    if headers:
        print("PASS: recorded slots, IIDs, signatures, and enums match supplied Microsoft headers: "
              + ", ".join(headers))
    else:
        print("NOTE: external SDK headers not supplied; checked against recorded SDK facts.")
    print("LIMIT: static declarations only; no Windows/Excel runtime execution performed.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
