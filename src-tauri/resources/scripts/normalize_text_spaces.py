"""Normalize pandoc/LaTeX unicode spaces in Word text so no small circles appear."""
from __future__ import annotations

import argparse
import json
import zipfile
from collections import Counter
from pathlib import Path

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

REPLACE_WITH_SPACE = {
    "\u00a0": "NBSP",
    "\u202f": "NARROW_NBSP",
    "\u2007": "FIGURE_SPACE",
    "\u2006": "SIX_PER_EM_SPACE",
    "\u2005": "FOUR_PER_EM_SPACE",
    "\u2009": "THIN_SPACE",
    "\u200a": "HAIR_SPACE",
    "\u2002": "EN_SPACE",
    "\u2003": "EM_SPACE",
    "\u2004": "THREE_PER_EM_SPACE",
}
DROP = {"\u200b": "ZERO_WIDTH_SPACE", "\ufeff": "BOM", "\u2060": "WORD_JOINER"}


def normalize_docx(
    source: Path,
    destination: Path,
    *,
    replace_tilde: bool = True,
    in_place: bool = False,
) -> dict:
    """Replace unicode spaces in all `w:t` nodes; OMML/MTEF/OLE data are untouched."""
    source, destination = source.resolve(), destination.resolve()
    if source == destination and not in_place:
        raise ValueError("destination equals source; pass in_place=True explicitly")
    if not source.is_file():
        raise FileNotFoundError(f"DOCX not found: {source}")
    destination.parent.mkdir(parents=True, exist_ok=True)

    counts: Counter[str] = Counter()
    changed_runs = 0
    changed_parts = []
    temp_destination = destination.with_name(destination.stem + ".tmp-spaces.docx")
    with zipfile.ZipFile(source) as package:
        files = {info.filename: package.read(info.filename) for info in package.infolist()}
        infos = list(package.infolist())

    for name in sorted(files):
        if not name.startswith("word/") or not name.endswith(".xml"):
            continue
        try:
            root = etree.fromstring(files[name])
        except Exception:
            continue
        part_changed = False
        for text_node in root.iter(f"{{{W}}}t"):
            if not text_node.text:
                continue
            original = text_node.text
            text = original
            for char, label in {**REPLACE_WITH_SPACE, **({"~": "TILDE"} if replace_tilde else {})}.items():
                if char in text:
                    counts[label] += text.count(char)
                    text = text.replace(char, " ")
            for char, label in DROP.items():
                if char in text:
                    counts[label] += text.count(char)
                    text = text.replace(char, "")
            if text != original:
                text_node.text = text
                text_node.set(XML_SPACE, "preserve")
                changed_runs += 1
                part_changed = True
        if part_changed:
            files[name] = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
            changed_parts.append(name)

    with zipfile.ZipFile(temp_destination, "w", zipfile.ZIP_DEFLATED) as output:
        for info in infos:
            output.writestr(info, files[info.filename])
    temp_destination.replace(destination)
    return {
        "source": str(source),
        "output": str(destination),
        "changed_runs": changed_runs,
        "changed_parts": changed_parts,
        "replaced_chars": dict(counts),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path)
    parser.add_argument("-o", "--out", type=Path, help="Output DOCX (default: <name>_clean.docx)")
    parser.add_argument(
        "--in-place", action="store_true", help="Explicitly allow overwriting the input copy"
    )
    parser.add_argument("--keep-tilde", action="store_true", help="Do not replace literal '~'")
    args = parser.parse_args()
    source = args.docx.resolve()
    destination = args.out.resolve() if args.out else (
        source if args.in_place else source.with_name(source.stem + "_clean.docx")
    )
    stats = normalize_docx(
        source,
        destination,
        replace_tilde=not args.keep_tilde,
        in_place=args.in_place,
    )
    print(json.dumps(stats, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
