"""Create Tauri updater latest.json from a .sig file for GitHub Releases."""
from __future__ import annotations

import argparse
import datetime
import json
from pathlib import Path


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--version", required=True)
    parser.add_argument("--sig", required=True, type=Path)
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--repo", required=True, help="owner/repo")
    parser.add_argument("--tag", required=True)
    parser.add_argument("--notes", default="MathType Studio update")
    parser.add_argument(
        "--asset-name",
        default="",
        help="Release asset filename (default: MathType.Studio_<version>_x64-setup.exe)",
    )
    args = parser.parse_args()
    signature = args.sig.read_text(encoding="utf-8").strip()
    asset = args.asset_name or f"MathType.Studio_{args.version}_x64-setup.exe"
    url = f"https://github.com/{args.repo}/releases/download/{args.tag}/{asset}"
    payload = {
        "version": args.version,
        "notes": args.notes,
        "pub_date": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "platforms": {
            "windows-x86_64": {
                "signature": signature,
                "url": url,
            }
        },
    }
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {args.out}")


if __name__ == "__main__":
    main()
