"""Verify a download with Python's standard library. Full mode checks the local runtime."""
import argparse
import hashlib
import importlib.metadata as metadata
import json
import os
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parent


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--files-only", action="store_true")
    args = parser.parse_args()
    manifest = json.loads((ROOT / "SHA256.json").read_text(encoding="utf-8"))
    for name in ("vector-ppt-word-pdf", "nature-figure", "nature-shared", "origin-figure"):
        if f"skills/{name}/SKILL.md" not in manifest:
            raise SystemExit(f"Incomplete manifest: {name}")
    for rel, expected in manifest.items():
        path = (ROOT / rel).resolve()
        if not path.is_relative_to(ROOT) or not path.is_file():
            raise SystemExit(f"Missing or invalid path: {rel}")
        if hashlib.sha256(path.read_bytes()).hexdigest() != expected:
            raise SystemExit(f"Modified: {rel}")
    print(f"Verified {len(manifest)} files.", flush=True)
    if args.files_only:
        return
    if os.name != "nt":
        raise SystemExit("Full checks require Windows. File verification passed.")
    missing = []
    for row in (ROOT / "requirements-windows.txt").read_text(encoding="utf-8-sig").splitlines():
        if not row.strip() or row.strip().startswith("#"):
            continue
        name, expected = row.strip().split("==")
        try:
            actual = metadata.version(name)
        except metadata.PackageNotFoundError:
            missing.append(name)
            continue
        if actual != expected:
            print(f"Version differs: {name} {actual}, tested baseline {expected}")
    if missing:
        raise SystemExit("Missing dependencies: " + ", ".join(missing))
    s = ROOT / "skills/vector-ppt-word-pdf/scripts"
    n = ROOT / "skills/nature-figure/scripts"
    env = dict(os.environ, PYTHONIOENCODING="utf-8", MPLBACKEND="Agg")
    for script, flags in [(s / "profile_check.py", []), (s / "recolour/palette.py", ["--selftest"]),
                          (n / "validate_figure.py", ["--self-test"]), (n / "house_layout.py", ["--self-test"])]:
        subprocess.run([sys.executable, "-B", str(script), *flags], check=True, cwd=ROOT, env=env)
    print("Style, palette, figure validator and layout passed. Office rendering is a separate test.")


if __name__ == "__main__":
    main()
