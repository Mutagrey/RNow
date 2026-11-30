"""Run the Mac development checks from any current directory."""
import argparse
from pathlib import Path
import subprocess
import sys
ROOT = Path(__file__).resolve().parents[1]


def run(args):
    subprocess.run(args, cwd=ROOT, check=True)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("layer", nargs="?", choices=("all", "js", "static", "browser"), default="all")
    layer = parser.parse_args().layer
    if layer in ("all", "static"):
        for script in ["project", "verify_config", "check_abi"]:
            run([sys.executable, f"tests/static/{script}.py"])
    if layer in ("all", "js"):
        unit = sorted(str(p.relative_to(ROOT)) for p in (ROOT / "tests/js").glob("*.test.*"))
        run(["node", "--test", *unit])
        for fixture in ["frontend", "workbench", "preview"]:
            run(["node", f"tests/js/{fixture}.cjs"])
    if layer in ("all", "browser"):
        run(["node", "tests/browser/run.cjs"])
