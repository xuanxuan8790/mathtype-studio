"""Scale a numbered MathType preview without changing its native MTEF stream."""
from __future__ import annotations

import argparse
import re
import zipfile
from pathlib import Path

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
V = "urn:schemas-microsoft-com:vml"


def find_equation_object(root: etree._Element, equation_number: str) -> etree._Element:
    token = f"({equation_number})"
    pattern = re.compile(r"(?<![\d\-])" + re.escape(token) + r"(?!\d)")
    candidates = []
    for paragraph in root.findall(f".//{{{W}}}p"):
        text = "".join(paragraph.itertext()).strip()
        match = pattern.search(text)
        if not match:
            continue
        objects = paragraph.findall(f".//{{{W}}}object")
        if not objects:
            continue
        trailing = text[match.end():].strip()
        candidates.append((not trailing, objects, text[:80]))
    if not candidates:
        raise ValueError(f"no paragraph with object and equation number {equation_number}")
    tail = [item for item in candidates if item[0]]
    pool = tail if tail else candidates
    objects = [obj for _, objs, _ in pool for obj in objs]
    if len(objects) != 1:
        snippets = [text for _, _, text in pool][:5]
        raise ValueError(
            f"expected one object for {equation_number}, got {len(objects)}; "
            f"candidate paragraphs={snippets}"
        )
    return objects[0]


def fit(path: Path, equation_number: str, scale: float) -> None:
    if not 0 < scale <= 1:
        raise ValueError("scale must be in (0, 1]")
    with zipfile.ZipFile(path) as source:
        root = etree.fromstring(source.read("word/document.xml"))
        obj = find_equation_object(root, equation_number)
        shape = obj.find(f"{{{V}}}shape")
        if shape is None:
            raise ValueError("equation has no VML preview")
        width_key = f"{{{W}}}dxaOrig" if obj.get(f"{{{W}}}dxaOrig") is not None else "dxaOrig"
        height_key = f"{{{W}}}dyaOrig" if obj.get(f"{{{W}}}dyaOrig") is not None else "dyaOrig"
        raw_width, raw_height = obj.get(width_key), obj.get(height_key)
        if raw_width is None or raw_height is None:
            raise ValueError("equation object has no dxaOrig/dyaOrig size")
        old_width, old_height = int(raw_width), int(raw_height)
        new_width, new_height = round(old_width * scale), round(old_height * scale)
        obj.set(width_key, str(new_width))
        obj.set(height_key, str(new_height))
        style = shape.get("style", "")
        style = re.sub(r"width:[\d.]+pt", f"width:{new_width / 20:.2f}pt", style)
        style = re.sub(r"height:[\d.]+pt", f"height:{new_height / 20:.2f}pt", style)
        shape.set("style", style)
        position = obj.getparent().find(f"{{{W}}}rPr/{{{W}}}position")
        if position is not None:
            old = int(position.get(f"{{{W}}}val"))
            position.set(f"{{{W}}}val", str(round(old * scale)))
        xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        temporary = path.with_name(path.stem + ".tmp.docx")
        with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as target:
            for info in source.infolist():
                data = xml if info.filename == "word/document.xml" else source.read(info.filename)
                target.writestr(info, data)
    temporary.replace(path)
    print(
        f"{equation_number}: {old_width}x{old_height} -> "
        f"{new_width}x{new_height} twips"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path)
    parser.add_argument("equation", help="Visible equation number, for example 3-7")
    parser.add_argument("scale", type=float)
    args = parser.parse_args()
    fit(args.docx, args.equation, args.scale)


if __name__ == "__main__":
    main()
