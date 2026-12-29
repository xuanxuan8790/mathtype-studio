"""Build a journal-style two-column DOCX (with OMML equations) from MinerU Markdown.

The output DOCX is then passed to convert_docx.py / mathtype-rs to replace OMML
with editable MathType Equation.DSMT4 OLE objects.
"""
from __future__ import annotations

import argparse
import copy
import html
import json
import re
import subprocess
import sys
import tempfile
import unicodedata
from html.parser import HTMLParser
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))
try:
    from sanitize_mineru_md import sanitize_math
except Exception:
    def sanitize_math(tex: str) -> str:
        return tex

CJK_RE = re.compile(r"[\u3400-\u9fff]")
SENTENCE_END = "。！？；：.!?;:”』）)】]"


def set_run_font(run, size_pt: float, bold: bool = False, italic: bool = False,
                 chinese: str = "宋体", latin: str = "Times New Roman"):
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.name = latin
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)
    rfonts.set(qn("w:eastAsia"), chinese)
    rfonts.set(qn("w:cs"), latin)


def split_math(text: str):
    """Split text into ('text', s) and ('math', tex) segments."""
    segs = []
    buf = []
    i = 0
    n = len(text)
    while i < n:
        if text[i] == "$":
            if text.startswith("$$", i):
                buf.append("$")
                i += 1
                continue
            j = i + 1
            while j < n:
                if text[j] == "$" and text[j - 1] != "\\":
                    break
                j += 1
            if j < n and text[j] == "$" and "\n" not in text[i + 1:j]:
                if buf:
                    segs.append(("text", "".join(buf)))
                    buf = []
                segs.append(("math", sanitize_math(text[i + 1:j]).strip()))
                i = j + 1
                continue
        buf.append(text[i])
        i += 1
    if buf:
        segs.append(("text", "".join(buf)))
    return segs


class _TableHTMLParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.rows = []
        self.cur_row = None
        self.cur_cell = None

    def handle_starttag(self, tag, attrs):
        tag = tag.lower()
        attrs = dict(attrs)
        if tag == "tr":
            self.cur_row = []
        elif tag in ("td", "th"):
            try:
                cs = int(attrs.get("colspan", 1) or 1)
            except ValueError:
                cs = 1
            try:
                rs = int(attrs.get("rowspan", 1) or 1)
            except ValueError:
                rs = 1
            self.cur_cell = {"text": [], "colspan": max(cs, 1), "rowspan": max(rs, 1)}
        elif tag == "br" and self.cur_cell is not None:
            self.cur_cell["text"].append("\n")

    def handle_endtag(self, tag):
        tag = tag.lower()
        if tag in ("td", "th") and self.cur_cell is not None and self.cur_row is not None:
            cell = self.cur_cell
            cell["text"] = "".join(cell["text"]).strip()
            self.cur_row.append(cell)
            self.cur_cell = None
        elif tag == "tr" and self.cur_row is not None:
            if self.cur_row:
                self.rows.append(self.cur_row)
            self.cur_row = None

    def handle_data(self, data):
        if self.cur_cell is not None:
            self.cur_cell["text"].append(data)


def parse_table_html(html: str):
    p = _TableHTMLParser()
    p.feed(html)
    return p.rows


def parse_markdown_blocks(md_text: str):
    lines = md_text.splitlines()
    blocks = []
    i = 0
    n = len(lines)
    while i < n:
        raw = lines[i]
        line = raw.strip()
        if not line:
            i += 1
            continue
        if line.startswith("# "):
            blocks.append({"kind": "h1", "text": line[2:].strip()})
            i += 1
            continue
        if line.startswith("## "):
            blocks.append({"kind": "h2", "text": line[3:].strip()})
            i += 1
            continue
        if line.startswith("$$"):
            if line == "$$":
                inner = []
                i += 1
                while i < n and lines[i].strip() != "$$":
                    inner.append(lines[i])
                    i += 1
                if i < n:
                    i += 1
                tex = "\n".join(inner).strip()
            else:
                end = line.rfind("$$")
                if end > 1:
                    tex = line[2:end].strip()
                else:
                    tex = line[2:].strip()
                    i += 1
                    while i < n and lines[i].strip() != "$$":
                        tex += "\n" + lines[i]
                        i += 1
                    if i < n:
                        i += 1
            blocks.append({"kind": "dmath", "tex": tex})
            continue
        if line.startswith("<table"):
            html = line
            while "</table>" not in html.lower() and i + 1 < n:
                i += 1
                html += "\n" + lines[i].strip()
            blocks.append({"kind": "table", "html": html})
            i += 1
            continue
        m = re.match(r"^!\[[^\]]*\]\(([^)]+)\)", line)
        if m:
            blocks.append({"kind": "image", "path": m.group(1).strip()})
            i += 1
            continue
        # paragraph: consume following non-empty lines unless a special block starts
        parts = [line]
        i += 1
        while i < n:
            nxt = lines[i].strip()
            if not nxt:
                break
            if (nxt.startswith("#") or nxt.startswith("$$") or nxt.startswith("<table")
                    or nxt.startswith("![")):
                break
            # Most MinerU paragraphs are single line; treat next line as continuation
            # only when previous line does not end like a finished sentence and
            # next line is not a caption/list marker.
            prev = parts[-1]
            if (prev and prev[-1] in SENTENCE_END) or re.match(
                r"^(?:[（(]?[0-9一二三四五六七八九十]+[）).、]|\(?[a-zA-Z]\)|图\s*\d|表\s*\d|Fig\.?|Table\s+\d|\[\d+\])",
                nxt,
            ):
                break
            parts.append(nxt)
            i += 1
        blocks.append({"kind": "para", "text": " ".join(parts).strip()})
    return blocks


def load_layout_context(md_path: Path):
    """Load bbox info from sibling content_list_v2.json and PDF page size."""
    md_dir = md_path.parent
    stem = md_path.stem
    cl_path = md_dir / f"{stem}_content_list_v2.json"
    img_bbox = {}
    table_bboxes = []
    if cl_path.is_file():
        try:
            cl = json.loads(cl_path.read_text(encoding="utf-8"))
            for page in cl:
                for it in page:
                    t = it.get("type")
                    if t in ("image", "chart"):
                        c = it.get("content") or {}
                        p = (c.get("image_source") or {}).get("path")
                        if p and it.get("bbox"):
                            img_bbox[Path(p).name] = it["bbox"]
                    elif t == "table" and it.get("bbox"):
                        table_bboxes.append(it["bbox"])
        except Exception:
            pass
    page_w, page_h = 595.11, 807.33
    pdf_path = None
    # sibling origin pdf if available
    for cand in md_dir.glob("*_origin.pdf"):
        pdf_path = cand
        break
    if pdf_path is not None:
        try:
            import fitz
            d = fitz.open(str(pdf_path))
            page_w, page_h = d[0].rect.width, d[0].rect.height
            d.close()
        except Exception:
            pass
    return img_bbox, table_bboxes, page_w, page_h


def bbox_to_wh(bbox, page_w, page_h):
    if not bbox:
        return None
    x0, y0, x1, y1 = bbox
    return (max(x1 - x0, 1) / 1000.0 * page_w, max(y1 - y0, 1) / 1000.0 * page_h)


def clean_para_text(text: str) -> str:
    text = text.replace("\u00a0", " ")
    text = re.sub(r"[ \t]+", " ", text).strip()
    return text


class JournalBuilder:
    def __init__(self, md_path: Path, pdf_path: Path | None, pandoc: str):
        self.md_path = md_path
        self.pdf_path = pdf_path
        self.pandoc = pandoc
        self.md_text = md_path.read_text(encoding="utf-8")
        self.img_bbox, self.table_bboxes, self.page_w, self.page_h = load_layout_context(md_path)
        if pdf_path and pdf_path.is_file():
            try:
                import fitz
                d = fitz.open(str(pdf_path))
                self.page_w, self.page_h = d[0].rect.width, d[0].rect.height
                d.close()
            except Exception:
                pass
        # layout metrics (pt), refined from the source PDF when available
        self.margin_l = 46.0
        self.margin_r = 46.0
        self.margin_top = 72.0
        self.margin_bottom = 56.0
        self.col_gap = 14.0
        self.body_size = 9.5
        self.line_spacing = 14.8
        self.title_zh_size = 18.0
        self.header_size = 8.0
        self.header_distance = 28.0
        self._detect_pdf_style()
        self.margin_lr = (self.margin_l + self.margin_r) / 2.0
        self.text_w = self.page_w - self.margin_l - self.margin_r
        self.col_w = (self.text_w - self.col_gap) / 2.0

        body = self.body_size
        self.front_zh_auth_size = round(body + 1.0, 1)
        self.front_zh_aff_size = max(8.0, round(body - 1.5, 1))
        self.front_zh_small_size = max(8.0, round(body - 1.5, 1))
        self.front_en_auth_size = max(9.0, round(body - 1.0, 1))
        self.front_en_small_size = max(7.5, round(body - 2.0, 1))
        self.heading_sizes = {
            1: round(body + 1.0, 1),
            2: round(body + 0.5, 1),
            3: round(body, 1),
        }
        self.ref_size = max(8.0, round(body - 1.5, 1))
        self.caption_size = max(7.5, round(body - 1.5, 1))
        self.subcap_size = max(7.0, round(body - 2.0, 1))
        self.table_size = max(7.5, round(body - 1.5, 1))

        self.formulas = []  # unique sanitized tex strings
        self._formula_set = set()
        self.model = []     # layout operations

    def _detect_pdf_style(self):
        if not self.pdf_path or not self.pdf_path.is_file():
            return
        try:
            import fitz
            import statistics
            d = fitz.open(str(self.pdf_path))
            self.page_w, self.page_h = d[0].rect.width, d[0].rect.height
            sizes = {}
            pitches = {}
            lefts, rights, tops = [], [], []
            title_sizes = []
            for pi in range(min(d.page_count, 6)):
                pg = d[pi]
                lines = []
                xs0, xs1 = [], []
                for b in pg.get_text("dict")["blocks"]:
                    if b.get("type") != 0:
                        continue
                    for l in b.get("lines", []):
                        x0, y0, x1, y1 = l["bbox"]
                        if pi == 0 and y0 < 230:
                            for s in l.get("spans", []):
                                if len((s.get("text") or "").strip()) >= 4:
                                    title_sizes.append(round(s.get("size", 0), 1))
                        if y0 < 72 or y1 > self.page_h - 45 or (x1 - x0) < 30:
                            continue
                        for s in l.get("spans", []):
                            txt = (s.get("text") or "").strip()
                            if not txt:
                                continue
                            sz = round(s.get("size", 0), 1)
                            if 8.0 <= sz <= 12.0:
                                sizes[sz] = sizes.get(sz, 0) + len(txt)
                        lines.append(y0)
                        xs0.append(x0)
                        xs1.append(x1)
                if lines:
                    lines.sort()
                    for a, b_ in zip(lines, lines[1:]):
                        dl = round(b_ - a, 1)
                        if 8.5 < dl < 25:
                            pitches[dl] = pitches.get(dl, 0) + 1
                    lefts.append(min(xs0))
                    rights.append(self.page_w - max(xs1))
                    if pi >= 1:
                        tops.append(lines[0])
            d.close()
            if sizes:
                mode_sz = max(sizes.items(), key=lambda kv: kv[1])[0]
                self.body_size = min(12.0, max(8.5, round(mode_sz * 2) / 2.0))
            if pitches:
                mode_pitch = max(pitches.items(), key=lambda kv: kv[1])[0]
                self.line_spacing = min(self.body_size * 1.9, max(self.body_size * 1.3, mode_pitch))
            if lefts and rights:
                self.margin_l = min(90.0, max(35.0, float(statistics.median(lefts))))
                self.margin_r = min(90.0, max(35.0, float(statistics.median(rights))))
            if tops:
                top_y = float(statistics.median(tops))
                self.margin_top = min(110.0, max(50.0, top_y - 4.0))
                self.header_distance = max(24.0, self.margin_top - 44.0)
            valid_titles = [t for t in title_sizes if 14.0 <= t <= 24.0]
            if valid_titles:
                self.title_zh_size = round(max(valid_titles) * 2) / 2.0
        except Exception:
            pass

    # ---------- model helpers ----------
    def reg_formula(self, tex: str) -> str:
        tex = sanitize_math(tex).strip()
        if not tex:
            return tex
        if tex not in self._formula_set:
            self._formula_set.add(tex)
            self.formulas.append(tex)
        return tex

    def text_segments(self, text: str):
        segs = []
        for kind, val in split_math(text):
            if kind == "text":
                segs.append(("text", val))
            else:
                val = val.strip()
                if val:
                    self.reg_formula(val)
                    segs.append(("math", val))
        return segs

    def add_para(self, style: str, text: str | None = None, segments=None, **kw):
        if segments is None:
            segments = self.text_segments(text or "")
        item = {"op": "para", "style": style, "segments": segments}
        item.update(kw)
        self.model.append(item)

    # ---------- parse markdown ----------
    def parse(self):
        blocks = parse_markdown_blocks(self.md_text)
        # attach table captions (preceding 表N/Table N paragraphs)
        cleaned = []
        i = 0
        while i < len(blocks):
            b = blocks[i]
            if b["kind"] == "table":
                caps = []
                # look back at most 2 paragraphs
                cnt = 0
                while cleaned and cleaned[-1]["kind"] == "para" and cnt < 2:
                    ptxt = cleaned[-1]["text"].strip()
                    if re.match(r"^(?:表\s*\d|Table\s+\d)", ptxt):
                        caps.insert(0, cleaned.pop()["text"].strip())
                        cnt += 1
                    else:
                        break
                b["captions"] = caps
            cleaned.append(b)
            i += 1
        blocks = cleaned

        # group figure blocks: image(s) + subcaptions + main captions
        grouped = []
        i = 0
        n = len(blocks)
        while i < n:
            b = blocks[i]
            if b["kind"] != "image":
                grouped.append(b)
                i += 1
                continue
            group = {"kind": "figure", "panels": [], "captions": []}
            while i < n:
                cur = blocks[i]
                if cur["kind"] == "image":
                    panel = {"path": cur["path"], "subcaption": ""}
                    # look ahead for subcaption or main caption
                    if i + 1 < n and blocks[i + 1]["kind"] == "para":
                        nt = blocks[i + 1]["text"].strip()
                        if re.match(r"^\(?[a-zA-Z]\)", nt):
                            panel["subcaption"] = nt
                            i += 1
                    group["panels"].append(panel)
                    i += 1
                    # after subcaption, continue if next block is another image
                    if i < n and blocks[i]["kind"] == "image":
                        continue
                    # else collect main captions if present
                    while i < n and blocks[i]["kind"] == "para":
                        ct = blocks[i]["text"].strip()
                        if re.match(r"^(?:图\s*\d|Fig\.?\s*\d)", ct):
                            group["captions"].append(ct)
                            i += 1
                        else:
                            break
                    break
                elif cur["kind"] == "para" and re.match(r"^\(?[a-zA-Z]\)", cur["text"].strip()):
                    # caption without a preceding image? skip attach
                    if group["panels"]:
                        group["panels"][-1]["subcaption"] = cur["text"].strip()
                    i += 1
                    continue
                else:
                    break
            grouped.append(group)
        blocks = grouped

        # front matter / body / references split
        h1_indices = [idx for idx, b in enumerate(blocks) if b["kind"] == "h1"]
        front_end = -1
        if len(h1_indices) >= 2:
            second_h1 = h1_indices[1]
            for idx in range(second_h1 + 1, len(blocks)):
                b = blocks[idx]
                if b["kind"] == "h2":
                    break
                if b["kind"] == "para" and re.match(r"^(?:Citation|引用格式)\b", b["text"].strip()):
                    front_end = idx
                    if (
                        idx + 1 < len(blocks)
                        and blocks[idx + 1]["kind"] == "para"
                        and blocks[idx + 1]["text"].strip().startswith("DOI")
                    ):
                        front_end = idx + 1
                    break
            if front_end < 0:
                # No explicit citation block: include front-like paragraphs after the
                # English title until the first body heading or long Chinese prose.
                front_end = second_h1
                for idx in range(second_h1 + 1, len(blocks)):
                    b = blocks[idx]
                    if b["kind"] != "para":
                        break
                    t = clean_para_text(b["text"])
                    if re.match(
                        r"^(?:摘\s*要|关键词|引用格式|DOI|Abstract|Key\s*words|Citation)\b",
                        t,
                        re.I,
                    ):
                        front_end = idx
                        continue
                    if t.startswith(("(", "（")):
                        front_end = idx
                        continue
                    if not CJK_RE.search(t) and len(t) < 500:
                        front_end = idx
                        continue
                    break
        elif len(h1_indices) == 1:
            front_end = h1_indices[0]
        front_blocks = blocks[: front_end + 1]
        rest = blocks[front_end + 1 :]

        # merge broken paragraph continuations in body
        merged = []
        for b in rest:
            if (merged and merged[-1]["kind"] == "para" and b["kind"] == "para"
                    and merged[-1]["text"] and merged[-1]["text"][-1] not in SENTENCE_END
                    and not re.match(r"^(?:[（(]?[0-9一二三四五六七八九十]+[）).、]|\(?[a-zA-Z]\)|\[\d+\]|参考文献|References)", b["text"].strip())):
                prev = merged[-1]["text"]
                nxt = b["text"].strip()
                sep = " " if (prev[-1].isascii() and nxt[:1].isascii()) else ""
                merged[-1]["text"] = prev + sep + nxt
            else:
                merged.append(dict(b))
        rest = merged

        # references split
        body_blocks = []
        refs = []
        in_refs = False
        for b in rest:
            if b["kind"] == "h2" and re.match(r"^(?:References|参考文献)\s*$", b["text"].strip(), re.I):
                in_refs = True
                continue
            if in_refs:
                if b["kind"] == "para":
                    t = b["text"].strip()
                    if re.match(r"^\[\d+\]", t):
                        refs.append(t)
                    elif refs:
                        sep = " " if (refs[-1][-1].isascii() and t[:1].isascii()) else ""
                        refs[-1] = refs[-1] + sep + t
            else:
                body_blocks.append(b)

        self.build_model(front_blocks, body_blocks, refs)

    # ---------- model building ----------
    def build_model(self, front_blocks, body_blocks, refs):
        # metadata from front matter
        meta = {"authors": "", "title_zh": "", "journal": "指挥与控制学报", "year": "", "vol": "", "issue": "", "pages": ""}
        for b in front_blocks:
            if b["kind"] == "h1" and not meta["title_zh"]:
                meta["title_zh"] = b["text"].strip()
            elif b["kind"] == "para" and not meta["authors"]:
                t = b["text"].strip()
                if t and not t.startswith(("(", "（", "摘要", "关键词", "引用格式", "DOI")):
                    meta["authors"] = t
        for b in front_blocks:
            if b["kind"] == "para":
                t = b["text"].strip()
                m = re.search(r"(\d{4})\s*[,，]\s*(\d+)\s*\(\s*(\d+)\s*\)\s*[:：]\s*([0-9\-–—]+)", t)
                if m:
                    meta["year"], meta["vol"], meta["issue"], meta["pages"] = m.groups()
                mj = re.match(r"^引用格式\s*.*?\]\.\s*([^,，]+)", t)
                if mj:
                    meta["journal"] = mj.group(1).strip()
        self.meta = meta

        # ---- front matter ----
        first_h1 = True
        saw_en_title = False
        for b in front_blocks:
            if b["kind"] == "h1":
                if first_h1:
                    first_h1 = False
                    self.add_para("title_zh", b["text"])
                else:
                    saw_en_title = True
                    self.add_para("title_en", b["text"])
            elif b["kind"] == "para":
                t = clean_para_text(b["text"])
                if not t:
                    continue
                if saw_en_title:
                    if re.match(r"^Abstract\b", t):
                        self.add_para("front_en_abs", t)
                    elif re.match(r"^Key\s*words\b", t, re.I):
                        self.add_para("front_en_kw", t)
                    elif re.match(r"^Citation\b", t):
                        self.add_para("front_en_cit", t)
                    elif t.startswith("(") or t.startswith("（"):
                        self.add_para("front_en_aff", t)
                    else:
                        self.add_para("front_en_auth", t)
                else:
                    if re.match(r"^摘\s*要", t):
                        self.add_para("front_zh_abs", t)
                    elif t.startswith("关键词"):
                        self.add_para("front_zh_kw", t)
                    elif t.startswith("引用格式"):
                        self.add_para("front_zh_cit", t)
                    elif t.startswith("DOI"):
                        self.add_para("front_zh_doi", t)
                    elif t.startswith(("(", "（")):
                        self.add_para("front_zh_aff", t)
                    else:
                        self.add_para("front_zh_auth", t)

        # switch to 2-column body
        self.model.append({"op": "section_cols", "cols": 2})

        # ---- body ----
        for idx, b in enumerate(body_blocks):
            k = b["kind"]
            if k == "h2":
                title = b["text"].strip()
                lvl = 1
                m = re.match(r"^(\d+(?:\.\d+)*)\.?\s*(?=\S)", title)
                if m:
                    lvl = min(len(m.group(1).split(".")), 3)
                self.add_para(f"heading{lvl}", title)
            elif k == "para":
                t = clean_para_text(b["text"])
                if not t:
                    continue
                self.add_para("body", t)
            elif k == "dmath":
                tex = b["tex"]
                num = None
                mt = re.search(r"\\tag\*?\s*\{\s*([^{}]+?)\s*\}", tex)
                if mt:
                    num = mt.group(1).strip()
                tex_clean = sanitize_math(tex).strip()
                self.reg_formula(tex_clean)
                self.add_para("display_eq", segments=[("math", tex_clean)], tag=num)
            elif k == "figure":
                self.add_figure(b)
            elif k == "table":
                self.add_table(b)
            else:
                pass

        # ---- references ----
        if refs:
            self.add_para("heading1", "参考文献")
            for r in refs:
                self.add_para("ref", r)

    def add_figure(self, b):
        panels = b["panels"]
        captions = b["captions"]
        # pre-register inline math in captions/subcaptions
        for p in panels:
            if p.get("subcaption"):
                p["sub_segments"] = self.text_segments(p["subcaption"])
            else:
                p["sub_segments"] = []
        caption_segments = [self.text_segments(c) for c in captions]
        # compute layout via bboxes
        bboxes = []
        for p in panels:
            bboxes.append(self.img_bbox.get(Path(p["path"]).name))
        dims = []
        for idx, p in enumerate(panels):
            bb = bboxes[idx]
            ip = self.md_path.parent / p["path"]
            px_ratio = None
            if ip.is_file():
                try:
                    with Image.open(ip) as im:
                        px_ratio = im.size[1] / max(im.size[0], 1)
                except Exception:
                    px_ratio = None
            if bb:
                w = bbox_to_wh(bb, self.page_w, self.page_h)[0]
            elif px_ratio is not None:
                with Image.open(ip) as im:
                    w = im.size[0] * 0.75
            else:
                w = 150.0
            h = w * (px_ratio if px_ratio else 0.75)
            dims.append((w, h))
        valid = [bb for bb in bboxes if bb]
        group_w = 0.0
        if valid:
            minx = min(bb[0] for bb in valid)
            maxx = max(bb[2] for bb in valid)
            group_w = (maxx - minx) / 1000.0 * self.page_w
        full = group_w > (self.col_w + 10)
        self.model.append({
            "op": "figure",
            "panels": panels,
            "bboxes": bboxes,
            "dims": dims,
            "captions": captions,
            "caption_segments": caption_segments,
            "fullwidth": full,
        })

    def add_table(self, b):
        tbl_idx = sum(1 for x in self.model if x.get("op") == "table")
        bbox = self.table_bboxes[tbl_idx] if tbl_idx < len(self.table_bboxes) else None
        w_pt = bbox_to_wh(bbox, self.page_w, self.page_h)[0] if bbox else self.col_w
        full = w_pt > (self.col_w + 10)
        rows = parse_table_html(b["html"])
        for r in rows:
            for cell in r:
                cell["segments"] = self.text_segments(cell["text"])
        captions = b.get("captions", [])
        caption_segments = [self.text_segments(c) for c in captions]
        self.model.append({
            "op": "table",
            "rows": rows,
            "captions": captions,
            "caption_segments": caption_segments,
            "fullwidth": full,
            "bbox": bbox,
        })

    # ---------- OMML generation ----------
    def build_omml_map(self, work_dir: Path):
        if not self.formulas:
            return {}
        md_lines = []
        for idx, tex in enumerate(self.formulas):
            one = tex.replace("\n", " ")
            md_lines.append(f"EQMARK{idx}0 ${one}$")
            md_lines.append("")
        md_file = work_dir / "omml_input.md"
        docx_file = work_dir / "omml_batch.docx"
        md_file.write_text("\n".join(md_lines), encoding="utf-8")
        proc = subprocess.run(
            [self.pandoc, str(md_file), "-f", "markdown", "-t", "docx", "-o", str(docx_file)],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
        )
        if proc.returncode != 0 or not docx_file.is_file():
            raise RuntimeError(f"pandoc OMML batch failed: {proc.stderr[:500]}")
        if proc.stderr.strip():
            print("[WARN] pandoc:", proc.stderr.strip()[:1000], file=sys.stderr)
        import zipfile
        with zipfile.ZipFile(docx_file) as z:
            xml = z.read("word/document.xml")
        root = etree.fromstring(xml)
        ns = {
            "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
        }
        omml = {}
        for p in root.findall(".//w:p", ns):
            text = "".join(t.text or "" for t in p.findall(".//w:t", ns))
            mm = re.search(r"EQMARK(\d+)0", text)
            if not mm:
                continue
            idx = int(mm.group(1))
            math = p.find(".//m:oMath", ns)
            if math is not None:
                raw_xml = etree.tostring(math, encoding="unicode")
                # MTEF is 16-bit; replace supplementary-plane alphanumeric math glyphs
                # (e.g. matematical italic Greek from \varOmega) with BMP equivalents.
                norm_chars = []
                for ch in raw_xml:
                    o = ord(ch)
                    if o > 0xFFFF or 0x1D400 <= o <= 0x1D7FF:
                        norm_chars.append(unicodedata.normalize("NFKC", ch))
                    else:
                        norm_chars.append(ch)
                omml[idx] = "".join(norm_chars)
        if len(omml) != len(self.formulas):
            missing = [i for i in range(len(self.formulas)) if i not in omml]
            raise RuntimeError(f"OMML missing for {len(missing)} formulas: {missing[:10]}")
        return {self.formulas[i]: xml for i, xml in omml.items()}

    # ---------- docx rendering ----------
    def render(self, out_path: Path, omml_map):
        self._formula_cursor = 0
        doc = Document()
        # Avoid python-docx default author metadata leaking into the output file.
        try:
            doc.core_properties.author = ""
            doc.core_properties.last_modified_by = ""
            doc.core_properties.comments = ""
            doc.core_properties.category = ""
            doc.core_properties.keywords = ""
            if self.meta.get("title_zh"):
                doc.core_properties.title = self.meta["title_zh"]
        except Exception:
            pass
        # normal style
        st = doc.styles["Normal"]
        st.font.name = "Times New Roman"
        st.font.size = Pt(9)
        rpr = st.element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.insert(0, rfonts)
        rfonts.set(qn("w:ascii"), "Times New Roman")
        rfonts.set(qn("w:hAnsi"), "Times New Roman")
        rfonts.set(qn("w:eastAsia"), "宋体")

        sec0 = doc.sections[0]
        self.setup_section(sec0, cols=1, first=True)
        self.setup_headers(sec0)

        # Section 1 default: single column
        cur_cols = 1
        item_iter = iter(self.model)
        for item in item_iter:
            op = item["op"]
            if op == "section_cols":
                want = item["cols"]
                if want != cur_cols:
                    sec = doc.add_section(WD_SECTION.CONTINUOUS)
                    self.setup_section(sec, cols=want)
                    cur_cols = want
            elif op == "para":
                self.render_para(doc, item, omml_map)
            elif op == "figure":
                if item["fullwidth"] and cur_cols != 1:
                    # peek not easy; switch to 1 col, render, then switch back to 2
                    sec = doc.add_section(WD_SECTION.CONTINUOUS)
                    self.setup_section(sec, cols=1)
                    cur_cols = 1
                    self.render_figure(doc, item, omml_map)
                    sec = doc.add_section(WD_SECTION.CONTINUOUS)
                    self.setup_section(sec, cols=2)
                    cur_cols = 2
                else:
                    self.render_figure(doc, item, omml_map)
            elif op == "table":
                if item["fullwidth"] and cur_cols != 1:
                    sec = doc.add_section(WD_SECTION.CONTINUOUS)
                    self.setup_section(sec, cols=1)
                    cur_cols = 1
                    self.render_table(doc, item, omml_map)
                    sec = doc.add_section(WD_SECTION.CONTINUOUS)
                    self.setup_section(sec, cols=2)
                    cur_cols = 2
                else:
                    self.render_table(doc, item, omml_map)

        # Ensure final section header settings not different first page
        for idx, sec in enumerate(doc.sections):
            if idx > 0:
                sec.different_first_page_header_footer = False
        doc.save(str(out_path))

    def setup_section(self, section, cols: int, first: bool = False):
        section.page_width = Pt(self.page_w)
        section.page_height = Pt(self.page_h)
        section.left_margin = Pt(self.margin_l)
        section.right_margin = Pt(self.margin_r)
        section.top_margin = Pt(self.margin_top)
        section.bottom_margin = Pt(self.margin_bottom)
        section.header_distance = Pt(self.header_distance)
        section.footer_distance = Pt(24)
        sectPr = section._sectPr
        # remove existing cols and add
        for old in sectPr.findall(qn("w:cols")):
            sectPr.remove(old)
        cols_el = OxmlElement("w:cols")
        cols_el.set(qn("w:num"), str(cols))
        cols_el.set(qn("w:space"), str(int(self.col_gap * 20)))
        cols_el.set(qn("w:equalWidth"), "1")
        sectPr.append(cols_el)
        # remove cloned page numbering restart from subsequent continuous sections
        for old in sectPr.findall(qn("w:pgNumType")):
            sectPr.remove(old)
        # page number start at journal page if first section (must precede w:cols)
        if first:
            pg = OxmlElement("w:pgNumType")
            try:
                start_page = int(re.split(r"[-–—]", self.meta.get("pages", "").strip())[0])
            except Exception:
                start_page = 1
            pg.set(qn("w:start"), str(start_page))
            cols_el.addprevious(pg)

    def _add_page_field(self, paragraph, size_pt=8.0):
        run = paragraph.add_run()
        set_run_font(run, size_pt)
        fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = " PAGE "
        fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
        txt = OxmlElement("w:t"); txt.text = "185"
        fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
        run._r.append(fld_begin); run._r.append(instr); run._r.append(fld_sep)
        run._r.append(txt); run._r.append(fld_end)

    def _add_bottom_border(self, paragraph, sz=4):
        pPr = paragraph._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), str(sz))
        bottom.set(qn("w:space"), "1")
        bottom.set(qn("w:color"), "000000")
        pBdr.append(bottom)
        pPr.append(pBdr)

    def setup_headers(self, section):
        section.different_first_page_header_footer = True
        meta = self.meta
        # default header (pages 2+): running title left + page number right
        header = section.header
        header.is_linked_to_previous = False
        p = header.paragraphs[0]
        p.text = ""
        p.paragraph_format.tab_stops.add_tab_stop(Pt(self.text_w), WD_TAB_ALIGNMENT.RIGHT)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = Pt(11)
        title_short = meta.get("title_zh") or "期刊论文"
        mname = re.search(r"[\u4e00-\u9fff]+", meta.get("authors", ""))
        author = mname.group(0) if mname else ""
        running = (f"{author} 等：" if author else "") + title_short
        r = p.add_run(running)
        set_run_font(r, 8.0)
        tab_run = p.add_run(); tab_run._r.append(OxmlElement("w:tab"))
        self._add_page_field(p, 8.0)
        self._add_bottom_border(p, 4)

        # first page header: journal masthead left + page number right
        # (only when publication metadata exists; drafts keep an empty first-page header)
        fh = section.first_page_header
        fh.is_linked_to_previous = False
        fp = fh.paragraphs[0]
        fp.text = ""
        if meta.get("year") or meta.get("vol"):
            fp.paragraph_format.tab_stops.add_tab_stop(Pt(self.text_w), WD_TAB_ALIGNMENT.RIGHT)
            fp.paragraph_format.space_after = Pt(0)
            fp.paragraph_format.line_spacing = Pt(11)
            journal = meta.get("journal") or ""
            info = journal
            if meta.get("year"):
                info += f"　{meta['year']}年"
            if meta.get("vol"):
                info += f"　第{meta['vol']}卷"
            if meta.get("issue"):
                info += f"　第{meta['issue']}期"
            r = fp.add_run(info)
            set_run_font(r, 8.0)
            tab_run = fp.add_run()
            tab_run._r.append(OxmlElement("w:tab"))
            self._add_page_field(fp, 8.0)
            self._add_bottom_border(fp, 4)

        # footers empty
        ff = section.first_page_footer
        ff.is_linked_to_previous = False
        fpp = ff.paragraphs[0]
        fpp.text = ""
        footer = section.footer
        footer.is_linked_to_previous = False
        ftp = footer.paragraphs[0]
        ftp.text = ""

    def next_omml(self, tex: str):
        # Find next occurrence index matching tex in order; we registered in build order,
        # so cursor matches exactly.
        idx = self._formula_cursor
        self._formula_cursor += 1
        raw = self._omml_map.get(idx)
        if raw is None:
            raise RuntimeError(f"OMML index {idx} missing")
        return etree.fromstring(raw.encode("utf-8"))

    def _add_text_runs(self, paragraph, text: str, size: float, bold: bool, chinese: str, latin: str):
        tokens = re.split(r"(<sup>.*?</sup>|<sub>.*?</sub>)", text, flags=re.S | re.I)
        for tok in tokens:
            if not tok:
                continue
            sup = sub = False
            low = tok.lower()
            if low.startswith("<sup>") and low.endswith("</sup>"):
                inner = tok[5:-6]
                sup = True
            elif low.startswith("<sub>") and low.endswith("</sub>"):
                inner = tok[5:-6]
                sub = True
            else:
                inner = re.sub(r"<[^>]+>", "", tok)
            inner = html.unescape(inner)
            if not inner:
                continue
            r = paragraph.add_run(inner)
            set_run_font(r, size, bold=bold, chinese=chinese, latin=latin)
            if sup:
                r.font.superscript = True
            if sub:
                r.font.subscript = True

    def add_segments(self, paragraph, segments, size=9.0, bold=False, chinese="宋体", latin="Times New Roman"):
        for seg in segments:
            if seg[0] == "text":
                txt = seg[1]
                if txt:
                    self._add_text_runs(paragraph, txt, size, bold, chinese, latin)
            else:
                raw = self._omml_map.get(seg[1])
                if raw is None:
                    raise RuntimeError(f"OMML missing for formula: {seg[1][:60]!r}")
                elem = etree.fromstring(raw.encode("utf-8"))
                paragraph._p.append(elem)

    def render_para(self, doc, item, omml_map):
        self._omml_map = omml_map
        style = item["style"]
        segs = item.get("segments", [])
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)

        if style == "title_zh":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.space_before = Pt(4); pf.space_after = Pt(4); pf.line_spacing = Pt(round(self.title_zh_size * 1.35, 1))
            self.add_segments(p, segs, size=self.title_zh_size, bold=True, chinese="宋体")
        elif style == "title_en":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.space_before = Pt(6); pf.space_after = Pt(2); pf.line_spacing = Pt(15)
            self.add_segments(p, segs, size=12.0, bold=True, chinese="Times New Roman", latin="Times New Roman")
        elif style == "front_zh_auth":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.space_before = Pt(2); pf.space_after = Pt(2); pf.line_spacing = Pt(round(self.front_zh_auth_size * 1.3, 1))
            self.add_segments(p, segs, size=self.front_zh_auth_size)
        elif style == "front_zh_aff":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.space_after = Pt(3); pf.line_spacing = Pt(max(10.0, round(self.front_zh_aff_size * 1.35, 1)))
            self.add_segments(p, segs, size=self.front_zh_aff_size)
        elif style in ("front_zh_abs", "front_zh_kw", "front_zh_cit", "front_zh_doi"):
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pf.line_spacing = Pt(max(10.5, round(self.body_size * 1.18, 1))); pf.space_after = Pt(2)
            self.add_segments(p, segs, size=self.front_zh_small_size)
        elif style == "front_en_auth":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.space_before = Pt(2); pf.space_after = Pt(1); pf.line_spacing = Pt(max(11.0, round(self.front_en_auth_size * 1.3, 1)))
            self.add_segments(p, segs, size=self.front_en_auth_size, chinese="Times New Roman")
        elif style == "front_en_aff":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.space_after = Pt(3); pf.line_spacing = Pt(max(9.5, round(self.front_en_small_size * 1.35, 1)))
            self.add_segments(p, segs, size=self.front_en_small_size, chinese="Times New Roman")
        elif style in ("front_en_abs", "front_en_kw", "front_en_cit"):
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pf.line_spacing = Pt(max(10.0, round(self.body_size * 1.12, 1))); pf.space_after = Pt(2)
            self.add_segments(p, segs, size=self.front_en_small_size, chinese="Times New Roman")
        elif style.startswith("heading"):
            lvl = int(style[-1]) if style[-1].isdigit() else 1
            hsize = self.heading_sizes.get(lvl, self.body_size)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.space_before = Pt({1: 7, 2: 5, 3: 4}.get(lvl, 4))
            pf.space_after = Pt({1: 3, 2: 2, 3: 1}.get(lvl, 1))
            pf.line_spacing = Pt(round(self.line_spacing, 1))
            pf.keep_with_next = True
            self.add_segments(p, segs, size=hsize, bold=True)
        elif style == "display_eq":
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            pf.space_before = Pt(3); pf.space_after = Pt(3); pf.line_spacing = 1.0
            pf.tab_stops.add_tab_stop(Pt(self.col_w / 2.0), WD_TAB_ALIGNMENT.CENTER)
            pf.tab_stops.add_tab_stop(Pt(self.col_w), WD_TAB_ALIGNMENT.RIGHT)
            tab1 = p.add_run(); tab1._r.append(OxmlElement("w:tab"))
            self.add_segments(p, segs, size=self.body_size)
            tag = item.get("tag")
            if tag:
                tab2 = p.add_run(); tab2._r.append(OxmlElement("w:tab"))
                r = p.add_run(f"({tag})")
                set_run_font(r, self.body_size)
        elif style == "ref":
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pf.space_after = Pt(1); pf.line_spacing = Pt(max(11.0, round(self.body_size * 1.15, 1)))
            pf.left_indent = Pt(14); pf.first_line_indent = Pt(-14)
            self.add_segments(p, segs, size=self.ref_size)
        else:  # body
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pf.line_spacing = Pt(self.line_spacing)
            pf.first_line_indent = Pt(self.body_size * 2.0)
            pf.space_after = Pt(0)
            self.add_segments(p, segs, size=self.body_size)

    def add_caption(self, doc, text: str, max_w_pt: float, segments=None):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.space_before = Pt(1); pf.space_after = Pt(4); pf.line_spacing = 1.0
        segs = segments if segments is not None else self.text_segments(text)
        is_en = not bool(CJK_RE.search(text))
        r_size = self.caption_size
        self.add_segments(p, segs, size=r_size, chinese=("Times New Roman" if is_en else "宋体"))

    def add_subcaption(self, doc, text: str, segments=None):
        if not text:
            return
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.space_before = Pt(0); pf.space_after = Pt(1); pf.line_spacing = 1.0
        segs = segments if segments is not None else self.text_segments(text)
        self.add_segments(p, segs, size=self.subcap_size, chinese="宋体")

    def insert_image_paragraph(self, doc, path: Path, w_pt: float, h_pt: float):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = Pt(max(12.0, min(h_pt + 2, 600.0)))
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        run = p.add_run()
        run.add_picture(str(path), width=Pt(w_pt), height=Pt(h_pt))
        return p

    def render_figure(self, doc, item, omml_map):
        self._omml_map = omml_map
        panels = item["panels"]
        bboxes = item["bboxes"]
        dims = item["dims"]
        full = item["fullwidth"]
        avail_w = self.text_w if full else self.col_w
        max_h = 560.0 if full else 500.0

        # Single panel
        if len(panels) == 1:
            p = panels[0]
            w, h = dims[0]
            ip = (self.md_path.parent / p["path"]).resolve()
            if not ip.is_file():
                return
            if not w or not h:
                with Image.open(ip) as im:
                    w, h = im.size[0] * 0.75, im.size[1] * 0.75
            scale = min(1.0, avail_w / w, max_h / h)
            w *= scale; h *= scale
            self.insert_image_paragraph(doc, ip, w, h)
            if p.get("sub_segments"):
                self.add_subcaption(doc, p["subcaption"], p["sub_segments"])
            for cap, segs in zip(item["captions"], item.get("caption_segments", [])):
                self.add_caption(doc, cap, avail_w, segs)
            return

        # Multi-panel: group panels into rows by overlapping y bbox
        rows_panels = []
        if all(bboxes):
            sorted_idx = sorted(range(len(panels)), key=lambda i: (bboxes[i][1], bboxes[i][0]))
            row_ys = []
            for i in sorted_idx:
                bb = bboxes[i]
                placed = False
                for row in rows_panels:
                    # overlap of y range
                    y0 = min(bboxes[j][1] for j in row)
                    y1 = max(bboxes[j][3] for j in row)
                    overlap = min(y1, bb[3]) - max(y0, bb[1])
                    if overlap > 0.3 * min(y1 - y0, bb[3] - bb[1]):
                        row.append(i)
                        placed = True
                        break
                if not placed:
                    rows_panels.append([i])
            for row in rows_panels:
                row.sort(key=lambda i: bboxes[i][0])
        else:
            for i in range(len(panels)):
                rows_panels.append([i])

        ncols = max(len(r) for r in rows_panels)
        # compute cell widths from panel bbox widths
        panel_w = []
        for i in range(len(panels)):
            w = dims[i][0] or 120.0
            panel_w.append(w)
        max_row_w = 0.0
        for row in rows_panels:
            max_row_w = max(max_row_w, sum(panel_w[i] for i in row))
        scale = min(1.0, avail_w / max_row_w) if max_row_w > 0 else 1.0

        table = doc.add_table(rows=len(rows_panels), cols=ncols)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        self._set_table_total_width(table, avail_w)
        # remove all borders
        self._set_table_borders(table, top=False, bottom=False, header=False)

        for r_idx, row in enumerate(rows_panels):
            for c_idx in range(ncols):
                cell = table.cell(r_idx, c_idx)
                cell.width = Pt(avail_w / ncols)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                p0 = cell.paragraphs[0]
                p0.paragraph_format.space_before = Pt(1)
                p0.paragraph_format.space_after = Pt(0)
                p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if c_idx < len(row):
                    i = row[c_idx]
                    panel = panels[i]
                    ip = (self.md_path.parent / panel["path"]).resolve()
                    if not ip.is_file():
                        continue
                    w, h = dims[i]
                    if not w or not h:
                        with Image.open(ip) as im:
                            w, h = im.size[0] * 0.75, im.size[1] * 0.75
                    w = w * scale; h = h * scale
                    run = p0.add_run()
                    run.add_picture(str(ip), width=Pt(w), height=Pt(h))
                    if panel.get("sub_segments"):
                        p1 = cell.add_paragraph()
                        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        p1.paragraph_format.space_before = Pt(0)
                        p1.paragraph_format.space_after = Pt(1)
                        p1.paragraph_format.line_spacing = Pt(10)
                        self.add_segments(p1, panel["sub_segments"], size=self.subcap_size)

        # set grid widths
        cell_w = avail_w / ncols
        for col in table.columns:
            col.width = Pt(cell_w)

        for cap, segs in zip(item["captions"], item.get("caption_segments", [])):
            self.add_caption(doc, cap, avail_w, segs)

    def _set_table_total_width(self, table, width_pt: float):
        tblPr = table._tbl.tblPr
        tblW = tblPr.find(qn("w:tblW"))
        if tblW is None:
            tblW = OxmlElement("w:tblW")
            tblPr.append(tblW)
        tblW.set(qn("w:type"), "dxa")
        tblW.set(qn("w:w"), str(int(round(width_pt * 20))))

    def _set_table_borders(self, table, top=True, bottom=True, header=True, sz=8):
        tblPr = table._tbl.tblPr
        borders = OxmlElement("w:tblBorders")
        for edge, on in (("top", top), ("bottom", bottom), ("left", False), ("right", False),
                         ("insideH", False), ("insideV", False)):
            el = OxmlElement(f"w:{edge}")
            if on:
                el.set(qn("w:val"), "single")
                el.set(qn("w:sz"), str(sz))
                el.set(qn("w:space"), "0")
                el.set(qn("w:color"), "000000")
            else:
                el.set(qn("w:val"), "nil")
            borders.append(el)
        old = tblPr.find(qn("w:tblBorders"))
        if old is not None:
            tblPr.remove(old)
        tblPr.append(borders)

    def _set_cell_border(self, cell, edge="bottom", sz=6):
        tcPr = cell._tc.get_or_add_tcPr()
        tcB = tcPr.find(qn("w:tcBorders"))
        if tcB is None:
            tcB = OxmlElement("w:tcBorders")
            tcPr.append(tcB)
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        tcB.append(el)

    def render_table(self, doc, item, omml_map):
        self._omml_map = omml_map
        rows = item["rows"]
        if not rows:
            return
        full = item["fullwidth"]
        avail_w = self.text_w if full else self.col_w
        for cap, segs in zip(item["captions"], item.get("caption_segments", [])):
            self.add_caption(doc, cap, avail_w, segs)
        # normalize grid
        ncols = max(sum(c["colspan"] for c in r) for r in rows)
        nrows = len(rows)
        grid = [[None] * ncols for _ in range(nrows)]
        for r_idx, r in enumerate(rows):
            c_idx = 0
            for cell in r:
                while c_idx < ncols and grid[r_idx][c_idx] is not None:
                    c_idx += 1
                if c_idx >= ncols:
                    break
                cs = min(cell["colspan"], ncols - c_idx)
                rs = min(cell["rowspan"], nrows - r_idx)
                # find free rows for colspan
                grid[r_idx][c_idx] = (cell, rs, cs)
                for dr in range(rs):
                    for dc in range(cs):
                        if (dr != 0 or dc != 0) and r_idx + dr < nrows and c_idx + dc < ncols:
                            grid[r_idx + dr][c_idx + dc] = "MERGED"
                c_idx += cs
        table = doc.add_table(rows=nrows, cols=ncols)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        self._set_table_borders(table, top=True, bottom=True, header=True, sz=8)
        col_w = avail_w / ncols
        self._set_table_total_width(table, avail_w)
        font_sz = self.table_size if ncols < 6 else max(7.5, round(self.table_size - 0.5, 1))
        for r_idx in range(nrows):
            for c_idx in range(ncols):
                slot = grid[r_idx][c_idx]
                if slot == "MERGED" or slot is None:
                    continue
                cell_data, rs, cs = slot
                cell = table.cell(r_idx, c_idx)
                if rs > 1 or cs > 1:
                    cell = cell.merge(table.cell(r_idx + rs - 1, c_idx + cs - 1))
                cell.width = Pt(col_w * cs)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(1)
                p.paragraph_format.line_spacing = 1.0
                segs = cell_data.get("segments")
                if segs is None:
                    segs = self.text_segments(cell_data["text"])
                self.add_segments(p, segs, size=font_sz)
                if r_idx == 0 and item.get("_header_border", True):
                    self._set_cell_border(cell, "bottom", 6)
        for c_idx in range(ncols):
            table.columns[c_idx].width = Pt(col_w)
        # small spacer paragraph after table
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(2)
        sp.paragraph_format.line_spacing = Pt(4)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--md", required=True)
    parser.add_argument("--pdf", default=None)
    parser.add_argument("--output", required=True)
    parser.add_argument("--pandoc", default="pandoc")
    parser.add_argument("--debug", action="store_true")
    args = parser.parse_args()

    md_path = Path(args.md).resolve()
    pdf_path = Path(args.pdf).resolve() if args.pdf else None
    out_path = Path(args.output).resolve()

    builder = JournalBuilder(md_path, pdf_path, args.pandoc)
    builder.parse()
    if args.debug:
        print("formulas:", len(builder.formulas))
        from collections import Counter
        print("ops:", Counter(x.get("op") for x in builder.model))
        for x in builder.model[:30]:
            if x.get("op") == "para":
                txt = "".join(s[1] for s in x.get("segments", []) if s[0] == "text")
                print(" ", x["style"], "|", txt[:70], "| tag", x.get("tag"))
            else:
                print(" ", x.get("op"), {k: v for k, v in x.items() if k in ("cols", "fullwidth", "captions")})
    with tempfile.TemporaryDirectory() as td:
        omml_map = builder.build_omml_map(Path(td))
    out_path.parent.mkdir(parents=True, exist_ok=True)
    builder.render(out_path, omml_map)
    print(f"Built journal DOCX: {out_path} (formulas={len(builder.formulas)})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
