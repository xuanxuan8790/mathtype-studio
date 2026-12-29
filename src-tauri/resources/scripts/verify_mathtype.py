"""Verify that source Office Math equations became native MathType OLE objects."""
from __future__ import annotations

import argparse
import io
import re
import zipfile
from pathlib import Path

import olefile
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
O = "urn:schemas-microsoft-com:office:office"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"

# Equation Native 流开头是 28 字节的 EQNOLEFILEHDR，之后才是 MTEF 头。
EQNOLEFILEHDR_SIZE = 28

# pandoc/LaTeX 的 ~ 与 unicode 空格会在 Word 中显示成小圆圈或异常空隙。
FORBIDDEN_TEXT_CHARS = {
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
    "\u205f": "MEDIUM_MATH_SPACE",
    "\u200b": "ZERO_WIDTH_SPACE",
    "\ufeff": "BOM",
    "\u2060": "WORD_JOINER",
}
DISPLAY_EQ_TEXT = re.compile(r"^\([^()]+\)$")


def part_name(target: str) -> str:
    normalized = target.replace("\\", "/").lstrip("/")
    return normalized if normalized.startswith("word/") else "word/" + normalized


def word_xml_parts(names: set[str]) -> list[str]:
    return sorted(name for name in names if name.startswith("word/") and name.endswith(".xml"))


def count_omml(package: zipfile.ZipFile, names: set[str]) -> int:
    total = 0
    for name in word_xml_parts(names):
        try:
            xml = etree.fromstring(package.read(name))
        except Exception:
            continue
        total += len(xml.findall(f".//{{{M}}}oMath"))
    return total


def scan_text_hygiene(package: zipfile.ZipFile, names: set[str]) -> dict:
    counts: dict[str, int] = {}
    samples = []
    literal_tildes = 0
    for name in word_xml_parts(names):
        try:
            xml = etree.fromstring(package.read(name))
        except Exception:
            continue
        for text_node in xml.iter(f"{{{W}}}t"):
            text = text_node.text or ""
            if "~" in text:
                literal_tildes += text.count("~")
            hit = False
            for char, label in FORBIDDEN_TEXT_CHARS.items():
                if char in text:
                    key = f"U+{ord(char):04X} {label}"
                    counts[key] = counts.get(key, 0) + text.count(char)
                    hit = True
            if hit and len(samples) < 5:
                samples.append({"part": name, "text": text[:80]})
    return {
        "forbidden_chars": counts,
        "samples": samples,
        "literal_tildes": literal_tildes,
    }


def nearest_paragraph(element: etree._Element) -> etree._Element | None:
    parent = element.getparent()
    while parent is not None and parent.tag != f"{{{W}}}p":
        parent = parent.getparent()
    return parent


def check_inline_spacing(root: etree._Element, shapes: list[etree._Element]) -> dict:
    """Flag inline previews taller than their paragraph's exact line box."""
    errors = []
    warnings = []
    max_ratio = None
    for index, shape in enumerate(shapes, 1):
        paragraph = nearest_paragraph(shape)
        if paragraph is None:
            continue
        spacing = paragraph.find(f"{{{W}}}pPr/{{{W}}}spacing")
        if spacing is None or spacing.get(f"{{{W}}}lineRule") != "exact":
            continue
        text = "".join(paragraph.itertext()).strip()
        if not text or DISPLAY_EQ_TEXT.match(text):
            continue
        raw_height = shape.get(f"{{{W}}}dyaOrig", shape.get("dyaOrig"))
        raw_line = spacing.get(f"{{{W}}}line")
        if raw_height is None or raw_line is None:
            continue
        try:
            height, line = int(raw_height), int(raw_line)
        except ValueError:
            continue
        if line <= 0:
            continue
        ratio = round(height / line, 3)
        max_ratio = ratio if max_ratio is None else max(max_ratio, ratio)
        if height > line:
            errors.append(
                (index, f"inline preview {height / 20:.2f}pt > exact line {line / 20:.2f}pt")
            )
        elif height > line - 30:
            warnings.append(
                (index, f"inline preview {height / 20:.2f}pt close to exact line {line / 20:.2f}pt")
            )
    return {
        "spacing_errors": errors,
        "spacing_warnings": warnings,
        "max_inline_line_ratio": max_ratio,
    }


def validate_native_stream(data: bytes) -> None:
    """Check the Equation Native stream header without decoding full MTEF."""
    if len(data) < EQNOLEFILEHDR_SIZE + 2:
        raise ValueError(f"Equation Native too short, length={len(data)}")
    mtef_version = data[28]
    product_marker = data[30] if len(data) > 30 else None
    # 保留实测通过的判据：偏移 28 为 MTEF 版本 5，或偏移 30 为产品标记 5。
    if mtef_version != 5 and product_marker != 5:
        raise ValueError(
            f"bad MTEF header, length={len(data)}, "
            f"byte28={mtef_version}, byte30={product_marker}"
        )
    if b"DSMT" not in data[28:48]:
        raise ValueError("MTEF signature not found")


def validate_geometry(obj: etree._Element) -> str | None:
    width = obj.get(f"{{{W}}}dxaOrig", obj.get("dxaOrig"))
    height = obj.get(f"{{{W}}}dyaOrig", obj.get("dyaOrig"))
    if width is None or height is None:
        return None
    try:
        if int(width) <= 0 or int(height) <= 0:
            return f"non-positive size: dxaOrig={width}, dyaOrig={height}"
    except ValueError:
        return f"non-numeric size: dxaOrig={width}, dyaOrig={height}"
    return None


def verify(source: Path | None, result: Path, *, ole_only: bool = False) -> dict:
    expected = None
    if source is not None and not ole_only:
        with zipfile.ZipFile(source) as package:
            source_names = set(package.namelist())
            expected = count_omml(package, source_names)
    with zipfile.ZipFile(result) as package:
        names = set(package.namelist())
        root = etree.fromstring(package.read("word/document.xml"))
        objects = root.findall(f".//{{{O}}}OLEObject")
        rel_root = etree.fromstring(package.read("word/_rels/document.xml.rels"))
        rels = {x.get("Id"): x.get("Target") for x in rel_root.findall(f"{{{PR}}}Relationship")}
        native_errors = []
        preview_errors = []
        geometry_errors = []
        native_ok = 0
        referenced_embeddings: set[str] = set()
        for index, obj in enumerate(objects, 1):
            target = rels.get(obj.get(f"{{{R}}}id"), "")
            part = part_name(target)
            referenced_embeddings.add(part)
            try:
                if part not in names:
                    raise ValueError(f"missing {part}")
                ole = olefile.OleFileIO(io.BytesIO(package.read(part)))
                streams = ["/".join(x) for x in ole.listdir()]
                if "Equation Native" not in streams:
                    raise ValueError(f"streams={streams}")
                data = ole.openstream("Equation Native").read()
                validate_native_stream(data)
                if b"Equation.DSMT4" not in ole.openstream("\x01CompObj").read():
                    raise ValueError("CompObj lacks Equation.DSMT4")
                native_ok += 1
            except Exception as exc:
                native_errors.append((index, str(exc)))
            geometry_error = validate_geometry(obj)
            if geometry_error:
                geometry_errors.append((index, geometry_error))
        shapes = root.findall(f".//{{{W}}}object")
        for index, shape in enumerate(shapes, 1):
            image = next((x for x in shape.iter() if etree.QName(x).localname == "imagedata"), None)
            if image is None:
                preview_errors.append((index, "no imagedata"))
                continue
            target = rels.get(image.get(f"{{{R}}}id"), "")
            part = part_name(target)
            if part not in names:
                preview_errors.append((index, f"missing {part}"))
        remaining = count_omml(package, names)
        hygiene = scan_text_hygiene(package, names)
        spacing = check_inline_spacing(root, shapes)
        all_embeddings = {n for n in names if n.startswith("word/embeddings/")}
        referenced = sorted(referenced_embeddings)
        prog_ids = [x.get("ProgID") for x in objects]
        stats = {
            "source_omml": expected,
            "ole_only": ole_only,
            "mathtype_ole": len(objects),
            "native_mtef": native_ok,
            "remaining_omml": remaining,
            "embeddings": len(referenced),
            "unreferenced_embeddings": sorted(all_embeddings - referenced_embeddings),
            "prog_ids": sorted(set(prog_ids)),
            "native_errors": native_errors,
            "preview_errors": preview_errors,
            "geometry_errors": geometry_errors,
            "bad_text_chars": hygiene["forbidden_chars"],
            "bad_text_samples": hygiene["samples"],
            "literal_tildes": hygiene["literal_tildes"],
            **spacing,
        }
        count_ok = (
            len(objects) > 0
            if ole_only
            else (expected == len(objects) and len(objects) > 0)
        )
        stats["passed"] = (
            count_ok
            and len(objects) == native_ok == len(referenced)
            and len(shapes) == len(objects)
            and remaining == 0
            and not native_errors
            and not preview_errors
            and not geometry_errors
            and not hygiene["forbidden_chars"]
            and not spacing["spacing_errors"]
            and set(prog_ids) == {"Equation.DSMT4"}
        )
        return stats


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "paths",
        nargs="+",
        type=Path,
        help="source.docx result.docx, or just result.docx with --ole-only",
    )
    parser.add_argument(
        "--ole-only",
        action="store_true",
        help="Verify a DOCX that already contains MathType OLE without source OMML comparison",
    )
    parser.add_argument("--json-out", type=Path, help="Write stats JSON to this file")
    args = parser.parse_args()
    if len(args.paths) == 2:
        source, result = args.paths
    elif len(args.paths) == 1 and args.ole_only:
        source, result = None, args.paths[0]
    else:
        raise SystemExit("Expected: SOURCE RESULT, or single RESULT with --ole-only")
    stats = verify(source, result, ole_only=args.ole_only)
    if args.json_out:
        import json

        args.json_out.parent.mkdir(parents=True, exist_ok=True)
        args.json_out.write_text(
            json.dumps(stats, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    for key, value in stats.items():
        print(f"{key}: {value}")
    if not stats["passed"]:
        raise SystemExit("MATH TYPE VERIFICATION FAILED")
    print("MATH TYPE VERIFICATION PASSED")


if __name__ == "__main__":
    main()
