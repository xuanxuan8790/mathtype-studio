"""Download a checksum-verified portable mathtype-rs release (no system install)."""
from __future__ import annotations

import argparse
import hashlib
import os
import platform
import shutil
import tempfile
import urllib.request
import zipfile
from pathlib import Path

DEFAULT_VERSION = "1.4.0"
REPOSITORY = "https://github.com/ouyangjiahong26/mathtype-rs"
USER_AGENT = "sugar-mathtype-docx/1.0"


def download(url: str, target: Path) -> None:
    request = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(request, timeout=120) as response, target.open("wb") as output:
        shutil.copyfileobj(response, output)


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as source:
        for chunk in iter(lambda: source.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--version", default=DEFAULT_VERSION)
    parser.add_argument("--dest", type=Path, help="Exact installation directory")
    parser.add_argument("--expected-sha256", help="Optional independently supplied ZIP hash")
    parser.add_argument("--force", action="store_true", help="Replace files in an existing destination")
    args = parser.parse_args()

    if platform.system() != "Windows":
        raise SystemExit("This installer currently supports Windows portable packages only")
    architecture = "arm64" if platform.machine().lower() in {"arm64", "aarch64"} else "x64"
    asset = f"mathtype-rs-{args.version}-windows-{architecture}.zip"
    base = f"{REPOSITORY}/releases/download/v{args.version}"
    destination = args.dest or Path.home() / ".agents" / "tools" / "mathtype-rs" / args.version
    executable = destination / "mathtype-rs.exe"
    if executable.exists() and not args.force:
        print(f"Already installed: {executable}")
        return

    with tempfile.TemporaryDirectory(prefix="sugar-mathtype-rs-") as temporary:
        work = Path(temporary)
        archive = work / asset
        checksums = work / "SHA256SUMS"
        print(f"Downloading {base}/{asset}")
        download(f"{base}/{asset}", archive)
        download(f"{base}/SHA256SUMS", checksums)
        expected = args.expected_sha256
        if expected is None:
            for line in checksums.read_text(encoding="utf-8-sig").splitlines():
                fields = line.split()
                if fields and fields[-1].lstrip("*") == asset:
                    expected = fields[0]
                    break
        if not expected:
            raise SystemExit(f"No SHA-256 entry found for {asset}")
        actual = sha256(archive)
        if actual.lower() != expected.lower():
            raise SystemExit(f"SHA-256 mismatch: expected {expected}, got {actual}")
        extracted = work / "extracted"
        with zipfile.ZipFile(archive) as package:
            package.extractall(extracted)
        destination.mkdir(parents=True, exist_ok=True)
        shutil.copytree(extracted, destination, dirs_exist_ok=True)
    if not executable.exists():
        raise SystemExit(f"Download completed but executable is missing: {executable}")
    print(f"Checksum verified: {actual}")
    print(f"Portable converter: {executable}")
    print("No add-in, OLE server, registry, or system configuration was changed")


if __name__ == "__main__":
    main()
