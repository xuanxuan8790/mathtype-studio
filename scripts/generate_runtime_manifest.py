"""Generate updates/runtime-manifest.json from runtime/ for GitHub hot updates."""
from __future__ import annotations

import argparse
import datetime
import hashlib
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
RUNTIME = ROOT / "runtime"
OUT = ROOT / "updates" / "runtime-manifest.json"


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--version", default="")
    parser.add_argument("--notes", default="")
    args = parser.parse_args()
    version = args.version or datetime.datetime.now(datetime.timezone.utc).strftime("%Y.%m.%d.%H%M")
    files = []
    for path in sorted(RUNTIME.rglob("*")):
        if not path.is_file() or "__pycache__" in path.parts or path.suffix == ".pyc":
            continue
        data = path.read_bytes()
        files.append(
            {
                "path": path.relative_to(RUNTIME).as_posix(),
                "sha256": hashlib.sha256(data).hexdigest(),
                "size": len(data),
            }
        )
    manifest = {"version": version, "notes": args.notes, "files": files}
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {OUT} ({len(files)} files, version {version})")


if __name__ == "__main__":
    main()
