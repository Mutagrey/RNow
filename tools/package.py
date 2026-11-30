"""Package a committed RNow source tree, or independently verify its ZIP inventory."""
import argparse
from hashlib import sha256
import io
import json
from pathlib import Path, PurePosixPath
import re
import subprocess
import tarfile
import tempfile
import zipfile

from sync import ROOT, SEMVER, product_version, sync, unique_keys


def git(*args):
    return subprocess.check_output(["git", *args], cwd=ROOT)


def line(data, name):
    return f"{sha256(data).hexdigest()}  {name}\n"


def verify(path):
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        if not names or len(set(names)) != len(names):
            raise ValueError("Missing or duplicate ZIP entries")
        prefixes = {PurePosixPath(n).parts[0] for n in names}
        if len(prefixes) != 1:
            raise ValueError("Expected one source directory")
        prefix = prefixes.pop() + "/"
        files = {}
        for name in names:
            item = PurePosixPath(name)
            if item.is_absolute() or ".." in item.parts or "\\" in name or len(item.parts) < 2:
                raise ValueError(f"Invalid archive path: {name}")
            files[name[len(prefix):]] = archive.read(name)
        recorded = files.pop("SHA256SUMS.txt").decode("utf-8")
        if recorded != "".join(line(files[k], k) for k in sorted(files)):
            raise ValueError("SHA-256 inventory mismatch")
        metadata = json.loads(files["DISTRIBUTION.json"])
        version = json.loads(files["config/product.json"])["version"]
        if metadata["version"] != version or not SEMVER.fullmatch(version) or prefix != f"RNow-{version}/":
            raise ValueError("Archive/product version mismatch")
        if f'RN_VERSION As String = "{version}"'.encode() not in files["native/config/RN_Config_Build.bas"]:
            raise ValueError("Native/product version mismatch")
        entry = json.loads(files["web/app.json"])["entry"]
        if entry == "plugins/studio/index.html" and json.loads(files["web/core/product.json"]) != {"version": version}:
            raise ValueError("Studio/product version mismatch")
        check_channel(metadata["channel"], version, metadata["commit"], metadata["windows"])
        return len(files)


def check_channel(channel, version, commit, windows):
    if channel not in ("snapshot", "prerelease", "release") or not re.fullmatch(r"[0-9a-f]{40}", commit):
        raise ValueError("Invalid channel or commit")
    pre = "-" in version.partition("+")[0]
    if channel == "prerelease" and not pre:
        raise ValueError("A prerelease requires a SemVer prerelease identifier")
    if channel != "release":
        if windows != {"x86": "NOT RUN", "x64": "NOT RUN"}:
            raise ValueError("Unqualified distribution has unexpected Windows metadata")
        return
    if pre or windows.get("commit") != commit or windows.get("version") != version:
        raise ValueError("Release requires stable SemVer and qualification of this exact commit/version")
    for arch in ("x86", "x64"):
        entry = windows.get(arch, {})
        if not isinstance(entry, dict) or any(entry.get(k) != "PASS" for k in ("compile", "selfCheck", "modeless", "reopen", "bindings", "stream32MiB", "twoProcesses", "chat", "vbaReview")):
            raise ValueError(f"Missing Windows qualification for {arch}")
        if not isinstance(entry.get("officeBuild"), str) or not entry["officeBuild"].strip():
            raise ValueError(f"Missing Office build for {arch}")


def package(out, channel, qualification):
    commit = git("rev-parse", "HEAD").decode().strip()
    if git("status", "--porcelain", "--untracked-files=no"):
        raise ValueError("Commit tracked source changes before packaging")
    sync()
    version = product_version()
    if qualification and channel != "release":
        raise ValueError("Qualification is recorded on release packages")
    windows = json.loads(qualification.read_text(), object_pairs_hook=unique_keys) if qualification else {"x86": "NOT RUN", "x64": "NOT RUN"}
    check_channel(channel, version, commit, windows)
    metadata = {"name": "RNow", "version": version, "channel": channel, "commit": commit, "windows": windows}
    files = {}
    # Read Git objects, independent of checkout EOL filters and local/untracked files.
    with tarfile.open(fileobj=io.BytesIO(git("archive", "--format=tar", commit))) as source:
        for item in source:
            if item.isdir():
                continue
            if not item.isfile():
                raise ValueError(f"Unexpected entry type: {item.name}")
            content = source.extractfile(item).read()
            if item.name.endswith((".bas", ".cls", "/ThisWorkbook_events.txt")):
                content = content.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")
            files[item.name] = content
    files["DISTRIBUTION.json"] = (json.dumps(metadata, indent=2, sort_keys=True) + "\n").encode()
    files["SHA256SUMS.txt"] = "".join(line(files[k], k) for k in sorted(files)).encode()
    out.mkdir(exist_ok=True, parents=True)
    suffix = "" if channel == "release" else f"-{channel}-{commit[:12]}"
    dest = out / f"RNow-{version}{suffix}.zip"
    with tempfile.TemporaryDirectory(dir=out) as tmp:
        staged = Path(tmp) / dest.name
        with zipfile.ZipFile(staged, "w", compression=zipfile.ZIP_STORED) as archive:
            for name, content in sorted(files.items()):
                entry = zipfile.ZipInfo(f"RNow-{version}/{name}", date_time=(1980, 1, 1, 0, 0, 0))
                entry.create_system = 3
                entry.external_attr = 0o100644 << 16
                archive.writestr(entry, content)
        verify(staged)
        digest = line(staged.read_bytes(), dest.name)
        # Publish only complete artifacts. A later check can always regenerate the sidecar.
        staged.replace(dest)
        sums = Path(tmp) / "checksum"
        sums.write_bytes(digest.encode())
        sums.replace(dest.with_suffix(".zip.sha256"))
    return dest


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--channel", choices=("snapshot", "prerelease", "release"), default="snapshot")
    cli.add_argument("--qualification", type=Path)
    cli.add_argument("--out", type=Path, default=ROOT / "dist")
    cli.add_argument("--verify", type=Path)
    args = cli.parse_args()
    try:
        if args.verify:
            print(f"PASS {verify(args.verify)} files in inventory")
        else:
            print(package(args.out, args.channel, args.qualification))
    except (KeyError, ValueError, OSError, zipfile.BadZipFile) as exc:
        cli.exit(1, f"{exc}\n")
