"""Crop MathType preview margins and keep inline formulas inside the line box.

Only preview PNG bytes and Word layout attributes are changed; native MTEF/OLE
streams are left untouched, so the formulas remain editable MathType objects.
"""
from __future__ import annotations

import argparse
import io
import json
import re
import zipfile
from collections import Counter
from pathlib import Path

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
V = "urn:schemas-microsoft-com:vml"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
WQ = "{%s}" % W
VQ = "{%s}" % V
RQ = "{%s}" % R

CAPTION_RE = re.compile(r"^(图|表)\s*\d+[-–—]\d+|^(Fig\.|Table)\s*\d+")
DISPLAY_RE = re.compile(r"^\(([^()]+)\)$")
ALGO_HEAD_RE = re.compile(r"^算法\s*\d+")
ALGO_STEP_RE = re.compile(r"^(输入：|输出：|\d+[:：])")


def text_of(el: etree._Element) -> str:
    return "".join(t.text or "" for t in el.iter(WQ + "t")).strip()


def section_widths(sect: etree._Element | None, default_w_pt: float = 470.0) -> tuple[float, float]:
    """Return (column_width_pt, text_width_pt) for a section."""
    text_w = default_w_pt
    cols = 1
    space_pt = 0.0
    if sect is not None:
        pg_sz = sect.find(WQ + "pgSz")
        pg_mar = sect.find(WQ + "pgMar")
        if pg_sz is not None and pg_mar is not None:
            try:
                total = int(pg_sz.get(WQ + "w", "11906"))
                left = int(pg_mar.get(WQ + "left", "1440"))
                right = int(pg_mar.get(WQ + "right", "1440"))
                if total - left - right > 0:
                    text_w = (total - left - right) / 20.0
            except Exception:
                pass
        cols_el = sect.find(WQ + "cols")
        if cols_el is not None:
            try:
                cols = max(1, int(cols_el.get(WQ + "num", "1")))
                space_pt = int(cols_el.get(WQ + "space", "720")) / 20.0
            except Exception:
                pass
    col_w = (text_w - space_pt * (cols - 1)) / cols if cols > 1 else text_w
    return col_w, text_w


def text_run_sizes(el: etree._Element) -> Counter:
    counter: Counter = Counter()
    for run in el.iter(WQ + "r"):
        if run.find(WQ + "object") is not None:
            continue
        if not "".join(t.text or "" for t in run.iter(WQ + "t")).strip():
            continue
        size = run.find(WQ + "rPr/" + WQ + "sz")
        if size is not None:
            counter[round(int(size.get(WQ + "val")) / 2, 1)] += 1
    return counter


def mode_size(counter: Counter, default: float) -> float:
    return counter.most_common(1)[0][0] if counter else default


def crop_preview(data: bytes) -> dict | None:
    """Crop transparent margins from a preview PNG, keeping a 1 px safety margin."""
    from PIL import Image

    image = Image.open(io.BytesIO(data))
    if image.mode != "RGBA":
        image = image.convert("RGBA")
    bbox = image.getchannel("A").getbbox()
    if not bbox:
        return None
    x0, y0, x1, y1 = bbox
    pad = 1
    x0 = max(0, x0 - pad)
    y0 = max(0, y0 - pad)
    x1 = min(image.width, x1 + pad)
    y1 = min(image.height, y1 + pad)
    cropped = image.crop((x0, y0, x1, y1))
    buffer = io.BytesIO()
    cropped.save(buffer, format="PNG")
    return {
        "bytes": buffer.getvalue(),
        "orig_w": image.width,
        "orig_h": image.height,
        "w": cropped.width,
        "h": cropped.height,
        "removed_bottom": image.height - y1,
    }


def set_attr(obj: etree._Element, attrs: tuple[str, ...], value: str) -> None:
    for attr in attrs:
        if obj.get(attr) is not None:
            obj.set(attr, value)
            return
    obj.set(attrs[0], value)


def set_style_size(style: str, width_pt: float, height_pt: float) -> str:
    if re.search(r"width:[\d.]+pt", style):
        style = re.sub(r"width:[\d.]+pt", f"width:{width_pt:.2f}pt", style)
    else:
        style = (style.rstrip(";") + ";" if style.strip() else "") + f"width:{width_pt:.2f}pt"
    if re.search(r"height:[\d.]+pt", style):
        style = re.sub(r"height:[\d.]+pt", f"height:{height_pt:.2f}pt", style)
    else:
        style = (style.rstrip(";") + ";" if style.strip() else "") + f"height:{height_pt:.2f}pt"
    return style


class Normalizer:
    def __init__(
        self,
        files: dict[str, bytes],
        rels: dict[str, str],
        *,
        base_size: float = 10.5,
        dpi: float = 600.0,
        caption_size: float = 9.0,
        algorithm_size: float = 8.0,
        inline_clearance_pt: float = 1.5,
        min_inline_height_pt: float = 11.5,
        max_inline_height_pt: float = 14.6,
    ) -> None:
        self.files = files
        self.rels = rels
        self.base_size = base_size
        self.px_pt = 72.0 / dpi
        self.caption_size = caption_size
        self.algorithm_size = algorithm_size
        self.inline_clearance_pt = inline_clearance_pt
        self.min_inline_height_pt = min_inline_height_pt
        self.max_inline_height_pt = max_inline_height_pt
        self.crop_cache: dict[str, dict | None] = {}
        self.stats: Counter = Counter()

    def media_path(self, rid: str) -> str:
        target = self.rels.get(rid, "").lstrip("/")
        return target if target.startswith("word/") else "word/" + target

    def get_crop(self, rid: str) -> dict | None:
        key = self.media_path(rid)
        if key not in self.crop_cache:
            data = self.files.get(key)
            info = crop_preview(data) if data is not None else None
            self.crop_cache[key] = info
            if info is not None:
                self.files[key] = info["bytes"]
        return self.crop_cache[key]

    def process_object(self, obj: etree._Element, factor: float, kind: str, max_w_pt: float | None = None) -> None:
        shape = obj.find(f"{VQ}shape")
        if shape is None:
            return
        imd = shape.find(f"{VQ}imagedata")
        if imd is None:
            return
        rid = imd.get(f"{RQ}id")
        if not rid:
            return
        info = self.get_crop(rid)
        if info is None:
            return

        scale = factor
        run = obj.getparent()
        paragraph = run.getparent() if run is not None else None
        while paragraph is not None and paragraph.tag != WQ + "p":
            paragraph = paragraph.getparent()
        max_h_pt = None
        if kind == "body":
            max_h_pt = self.max_inline_height_pt
            if paragraph is not None:
                spacing = paragraph.find(WQ + "pPr/" + WQ + "spacing")
                if spacing is not None and spacing.get(WQ + "lineRule") == "exact":
                    line_twips = int(spacing.get(WQ + "line", "320"))
                    line_pt = line_twips / 20.0
                    max_h_pt = max(
                        self.min_inline_height_pt,
                        line_pt - self.inline_clearance_pt,
                    )
        elif kind == "algorithm":
            max_h_pt = self.algorithm_size + 1.6
        if max_h_pt is not None:
            raw_h_pt = info["h"] * self.px_pt * factor
            if raw_h_pt > max_h_pt:
                scale = max_h_pt / (info["h"] * self.px_pt)
        if max_w_pt is not None:
            raw_w_pt = info["w"] * self.px_pt * factor
            if raw_w_pt > max_w_pt:
                scale = min(scale, max_w_pt / (info["w"] * self.px_pt))

        w_pt = info["w"] * self.px_pt * scale
        h_pt = info["h"] * self.px_pt * scale
        shape.set("style", set_style_size(shape.get("style", ""), w_pt, h_pt))
        set_attr(obj, (f"{WQ}dxaOrig", "dxaOrig"), str(round(w_pt * 20)))
        set_attr(obj, (f"{WQ}dyaOrig", "dyaOrig"), str(round(h_pt * 20)))

        rpr = run.find(WQ + "rPr") if run is not None else None
        position = rpr.find(WQ + "position") if rpr is not None else None
        pos_val = 0.0
        if rpr is not None and position is not None and position.get(WQ + "val") is not None:
            old_half_points = int(position.get(WQ + "val"))
            shift_down = -old_half_points / 2.0
            removed_pt = info["removed_bottom"] * self.px_pt
            new_shift = (shift_down - removed_pt) * scale
            pos_val = float(round(-new_shift * 2))
            position.set(WQ + "val", str(int(pos_val)))
        if kind == "display_eq" and paragraph is not None:
            below_pt = max(0.0, -pos_val / 2.0)
            above_pt = h_pt - below_pt
            before_pt = max(0.0, 6.5 - max(0.0, 12.1 - above_pt))
            ppr = paragraph.find(WQ + "pPr")
            if ppr is not None:
                spacing = ppr.find(WQ + "spacing")
                if spacing is not None:
                    spacing.set(WQ + "before", str(int(round(before_pt * 20))))
        self.stats[kind] += 1

    def process_table(self, table: etree._Element) -> None:
        for row in table.findall(f"{WQ}tr"):
            row_default = mode_size(text_run_sizes(row), 7.5)
            for cell in row.findall(f"{WQ}tc"):
                cell_default = mode_size(text_run_sizes(cell), row_default)
                factor = cell_default / self.base_size
                for obj in cell.findall(f".//{WQ}object"):
                    self.process_object(obj, factor, "table")

    def process_body(self, body: etree._Element) -> None:
        # OOXML section break semantics: a paragraph carrying w:pPr/w:sectPr ends
        # the preceding section; the body-level sectPr describes the final section.
        # Width caps must use each section's column width (two-column layouts need
        # display equations scaled down to stay inside a single column).
        chunks: list[tuple[list[etree._Element], etree._Element | None]] = []
        current: list[etree._Element] = []
        for child in list(body):
            if etree.QName(child).localname == "sectPr":
                continue
            current.append(child)
            if etree.QName(child).localname == "p":
                ppr = child.find(WQ + "pPr")
                sect = ppr.find(WQ + "sectPr") if ppr is not None else None
                if sect is not None:
                    chunks.append((current, sect))
                    current = []
        if current:
            chunks.append((current, body.find(WQ + "sectPr")))
        for elements, sect in chunks:
            col_w, text_w = section_widths(sect)
            self._process_section_elements(elements, col_w, text_w)

    def _process_section_elements(self, elements: list[etree._Element], col_w: float, text_w: float) -> None:
        in_algorithm = False
        for child in elements:
            tag = etree.QName(child).localname
            if tag == "tbl":
                self.process_table(child)
                continue
            if tag != "p":
                continue
            objects = child.findall(f".//{WQ}object")
            if not objects:
                text = text_of(child)
                if ALGO_HEAD_RE.match(text):
                    in_algorithm = True
                elif in_algorithm and not ALGO_STEP_RE.match(text):
                    in_algorithm = False
                continue
            text = text_of(child)
            max_w = max(40.0, col_w - 6.0)
            if CAPTION_RE.match(text):
                factor, kind = self.caption_size / self.base_size, "caption"
                max_w = max(40.0, col_w - 4.0)
            else:
                display = DISPLAY_RE.match(text)
                if display and len(objects) == 1:
                    factor, kind = 1.0, "display_eq"
                    # leave room for the right-aligned equation number
                    max_w = max(40.0, col_w - 24.0)
                elif ALGO_HEAD_RE.match(text):
                    in_algorithm = True
                    factor, kind = 1.0, "algorithm_caption"
                    max_w = max(40.0, col_w - 4.0)
                elif in_algorithm and ALGO_STEP_RE.match(text):
                    factor, kind = self.algorithm_size / self.base_size, "algorithm"
                    max_w = max(40.0, col_w - 4.0)
                else:
                    if in_algorithm:
                        in_algorithm = False
                    factor, kind = 1.0, "body"
                    max_w = max(40.0, col_w - 6.0)
            for obj in objects:
                self.process_object(obj, factor, kind, max_w_pt=max_w)


def process_docx(
    source: Path,
    destination: Path,
    *,
    in_place: bool = False,
    **options,
) -> dict:
    source, destination = source.resolve(), destination.resolve()
    if source == destination and not in_place:
        raise ValueError("destination equals source; pass in_place=True explicitly")
    if not source.is_file():
        raise FileNotFoundError(f"DOCX not found: {source}")
    destination.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(source) as package:
        infos = list(package.infolist())
        files = {info.filename: package.read(info.filename) for info in infos}
    root = etree.fromstring(files["word/document.xml"])
    rels_root = etree.fromstring(files["word/_rels/document.xml.rels"])
    rels = {
        rel.get("Id"): rel.get("Target")
        for rel in rels_root.findall(f"{{{PR}}}Relationship")
    }
    body = root.find(WQ + "body")
    if body is None:
        raise ValueError("word/document.xml has no body")
    normalizer = Normalizer(files, rels, **options)
    normalizer.process_body(body)
    files["word/document.xml"] = etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    temp_destination = destination.with_name(destination.stem + ".tmp-previews.docx")
    with zipfile.ZipFile(temp_destination, "w", zipfile.ZIP_DEFLATED) as output:
        for info in infos:
            output.writestr(info, files[info.filename])
    temp_destination.replace(destination)
    return {
        "source": str(source),
        "output": str(destination),
        "objects": dict(normalizer.stats),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path)
    parser.add_argument("-o", "--out", type=Path, help="Output DOCX (default: <name>_scaled.docx)")
    parser.add_argument("--in-place", action="store_true", help="Explicitly allow overwriting the input copy")
    parser.add_argument("--base-size", type=float, default=10.5, help="Body equation size in points")
    parser.add_argument("--dpi", type=float, default=600.0, help="Preview DPI used during conversion")
    parser.add_argument("--caption-size", type=float, default=9.0)
    parser.add_argument("--algorithm-size", type=float, default=8.0)
    parser.add_argument("--inline-clearance-pt", type=float, default=1.5)
    parser.add_argument("--min-inline-height-pt", type=float, default=11.5)
    parser.add_argument("--max-inline-height-pt", type=float, default=14.6)
    args = parser.parse_args()
    source = args.docx.resolve()
    destination = args.out.resolve() if args.out else (
        source if args.in_place else source.with_name(source.stem + "_scaled.docx")
    )
    stats = process_docx(
        source,
        destination,
        in_place=args.in_place,
        base_size=args.base_size,
        dpi=args.dpi,
        caption_size=args.caption_size,
        algorithm_size=args.algorithm_size,
        inline_clearance_pt=args.inline_clearance_pt,
        min_inline_height_pt=args.min_inline_height_pt,
        max_inline_height_pt=args.max_inline_height_pt,
    )
    print(json.dumps(stats, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
