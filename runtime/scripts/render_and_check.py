"""Open a DOCX through Word, export PDF, and run non-visual page checks."""
from __future__ import annotations

import argparse
import re
import zipfile
from pathlib import Path

from lxml import etree

O = "urn:schemas-microsoft-com:office:office"


def count_ole_objects(docx: Path) -> int:
    with zipfile.ZipFile(docx) as package:
        root = etree.fromstring(package.read("word/document.xml"))
    return len(root.findall(f".//{{{O}}}OLEObject"))


def render_document(
    docx: Path,
    pdf: Path,
    preview_dir: Path | None = None,
    probes: list[str] | None = None,
    expected_images: int | None = None,
) -> dict:
    import fitz
    import win32com.client as win32

    probes = probes or []
    docx, pdf = docx.resolve(), pdf.resolve()
    if not docx.is_file():
        raise FileNotFoundError(f"DOCX not found: {docx}")
    pdf.parent.mkdir(parents=True, exist_ok=True)
    if preview_dir:
        preview_dir.mkdir(parents=True, exist_ok=True)

    ole_in_docx = count_ole_objects(docx)
    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    document = None
    try:
        document = word.Documents.Open(str(docx), ReadOnly=True, AddToRecentFiles=False)
        pages = document.ComputeStatistics(2)
        print(f"Word opened document; pages={pages}")
        document.SaveAs2(str(pdf), FileFormat=17)
    finally:
        if document is not None:
            try:
                document.Close(0)
            except Exception:
                pass
            document = None
        try:
            word.Quit()
        except Exception:
            pass
        del word

    blank, outside_text, outside_images = [], [], []
    image_occurrences = 0
    text_parts = []
    with fitz.open(pdf) as rendered:
        page_count = rendered.page_count
        for index, page in enumerate(rendered, 1):
            text = page.get_text()
            text_parts.append(text)
            images = page.get_image_info()
            image_occurrences += len(images)
            if len(text.strip()) < 20 and not images:
                blank.append(index)
            for block in page.get_text("blocks"):
                x0, y0, x1, y1 = block[:4]
                if (
                    x0 < -2
                    or y0 < -2
                    or x1 > page.rect.width + 2
                    or y1 > page.rect.height + 2
                ):
                    outside_text.append((index, block[:4]))
            for image in images:
                x0, y0, x1, y1 = image["bbox"]
                if (
                    x0 < -1
                    or y0 < -1
                    or x1 > page.rect.width + 1
                    or y1 > page.rect.height + 1
                ):
                    outside_images.append((index, image["bbox"]))
            if preview_dir:
                page.get_pixmap(dpi=110).save(preview_dir / f"p{index:02d}.png")
            print(f"page {index:02d}: chars={len(text.strip())}, image_occurrences={len(images)}")

    all_text = "\n".join(text_parts)
    leftovers = re.findall(r"\\(?:begin|end|ref|label|textbf|ziju|frac|sum|int|left|right)\b", all_text)
    missing_probes = [probe for probe in probes if probe not in all_text]
    bad_chars = {}
    for char in ("\u00a0", "\u202f", "\u2006", "\u2009", "\u200b", "\u2002", "\u2003", "\u205f"):
        if char in all_text:
            bad_chars[f"U+{ord(char):04X}"] = all_text.count(char)
    failed_reasons = []
    if bad_chars:
        failed_reasons.append(f"small-circle/unicode-space chars in PDF text: {bad_chars}")
    if expected_images is not None and image_occurrences != expected_images:
        failed_reasons.append(
            f"expected {expected_images} image occurrences, got {image_occurrences}"
        )
    if image_occurrences < ole_in_docx:
        failed_reasons.append(
            f"PDF has {image_occurrences} images, fewer than {ole_in_docx} OLE objects"
        )
    if blank:
        failed_reasons.append(f"blank pages: {blank}")
    if outside_text:
        failed_reasons.append(f"out-of-page text blocks: {outside_text[:10]}")
    if outside_images:
        failed_reasons.append(f"out-of-page images: {outside_images[:10]}")
    if "??" in all_text:
        failed_reasons.append("unresolved references '??'")
    if leftovers:
        failed_reasons.append(f"raw LaTeX leftovers: {leftovers[:10]}")
    if missing_probes:
        failed_reasons.append(f"missing probes: {missing_probes}")

    stats = {
        "pdf": str(pdf),
        "pages": page_count,
        "image_occurrences": image_occurrences,
        "ole_in_docx": ole_in_docx,
        "blank_pages": blank,
        "out_of_page_text": outside_text[:10],
        "out_of_page_images": outside_images[:10],
        "unresolved_refs": all_text.count("??"),
        "raw_latex_leftovers": leftovers[:10],
        "bad_text_chars": bad_chars,
        "missing_probes": missing_probes,
        "failed_reasons": failed_reasons,
        "passed": not failed_reasons,
        "visual_check_required": True,
    }
    return stats


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path)
    parser.add_argument("--pdf", type=Path, required=True)
    parser.add_argument("--preview-dir", type=Path)
    parser.add_argument("--expected-images", type=int)
    parser.add_argument("--probe", action="append", default=[])
    parser.add_argument("--json-out", type=Path, help="Write stats JSON to this file")
    args = parser.parse_args()
    stats = render_document(
        args.docx,
        args.pdf,
        args.preview_dir,
        probes=args.probe,
        expected_images=args.expected_images,
    )
    if args.json_out:
        import json

        args.json_out.parent.mkdir(parents=True, exist_ok=True)
        args.json_out.write_text(
            json.dumps(stats, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    for key, value in stats.items():
        print(f"{key}: {value}")
    if not stats["passed"]:
        raise SystemExit("LAYOUT CHECK FAILED")
    print("LAYOUT CHECK PASSED (non-visual checks only)")


if __name__ == "__main__":
    main()
