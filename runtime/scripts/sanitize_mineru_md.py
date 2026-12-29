"""Sanitize MinerU Markdown LaTeX for Pandoc/texmath conversion and fit images."""
from __future__ import annotations

import re
import sys
from pathlib import Path

# Formatting commands that texmath cannot parse when wrapping a control sequence (e.g. \textit{\xi}).
_WRAP_COMMANDS = (
    "textit", "textbf", "textsf", "texttt", "textrm", "text",
    "mathrm", "mathbf", "mathit", "mathsf", "mathtt", "mathcal",
)

_GREEK_CAPS = (
    "Alpha", "Beta", "Gamma", "Delta", "Epsilon", "Zeta", "Eta", "Theta",
    "Iota", "Kappa", "Lambda", "Mu", "Nu", "Xi", "Omicron", "Pi", "Rho",
    "Sigma", "Tau", "Upsilon", "Phi", "Chi", "Psi", "Omega",
)
_IT_GREEK_RE = re.compile(r"\\(?:it|bf|rm)(" + "|".join(_GREEK_CAPS) + r")\b")
_VAR_CAP_RE = re.compile(r"\\var(" + "|".join(n for n in _GREEK_CAPS if n not in ("Epsilon", "Omicron")) + r")\b")
_CAL_BRACE_RE = re.compile(r"\{\s*\\cal\s+([A-Za-z])\s*\}")
_CAL_RE = re.compile(r"\\cal\s+([A-Za-z])")

# Page-safe maximum image display size (A4 with 1in margins: content ~6.27in x 9.69in).
MAX_IMG_W_PT = 5.6 * 72
MAX_IMG_H_PT = 6.8 * 72
_IMG_RE = re.compile(r"(!\[[^\]]*\]\()([^)\s]+)(\))")


def _find_group_end(text: str, open_idx: int) -> int:
    """Return index of matching '}' for '{' at open_idx, or -1."""
    depth = 0
    i = open_idx
    n = len(text)
    while i < n:
        ch = text[i]
        if ch == "\\":
            i += 2
            continue
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return i
        i += 1
    return -1


def sanitize_math(tex: str) -> str:
    # 0) normalize common MinerU/old-TeX constructs that texmath rejects or that
    #    become supplementary-plane math italic glyphs unsupported by 16-bit MTEF.
    tex = _IT_GREEK_RE.sub(lambda m: "\\" + m.group(1), tex)
    tex = _VAR_CAP_RE.sub(lambda m: "\\" + m.group(1), tex)
    tex = _CAL_BRACE_RE.sub(lambda m: "\\mathcal{" + m.group(1) + "}", tex)
    tex = _CAL_RE.sub(lambda m: "\\mathcal{" + m.group(1) + "}", tex)
    tex = re.sub(r"\\cfrac\b", r"\\frac", tex)
    # 1) remove equation number tags: \tag{...}, \tag*{...}
    tex = re.sub(r"\\tag\*?\s*\{[^{}]*\}", "", tex)
    # 2) unwrap formatting commands whose argument contains a backslash command
    out = []
    i = 0
    n = len(tex)
    pattern = re.compile(r"\\(?:" + "|".join(_WRAP_COMMANDS) + r")\s*\{")
    while i < n:
        m = pattern.match(tex, i)
        if m:
            brace = m.end() - 1
            end = _find_group_end(tex, brace)
            if end != -1:
                inner = tex[brace + 1:end]
                if "\\" in inner:
                    # Drop the wrapper and keep inner content; recurse for nested cases.
                    out.append(sanitize_math(inner))
                    i = end + 1
                    continue
        out.append(tex[i])
        i += 1
    return "".join(out)


def sanitize_markdown(text: str) -> str:
    # Protect display math first, then inline math.
    result = []
    i = 0
    n = len(text)
    while i < n:
        if text.startswith("$$", i):
            end = text.find("$$", i + 2)
            if end == -1:
                result.append(text[i:])
                break
            inner = text[i + 2:end]
            result.append("$$" + sanitize_math(inner) + "$$")
            i = end + 2
            continue
        if text[i] == "$":
            # inline math: find unescaped closing $
            j = i + 1
            while j < n:
                if text[j] == "$" and text[j - 1] != "\\":
                    break
                if text.startswith("$$", j):
                    break
                j += 1
            if j < n and text[j] == "$":
                inner = text[i + 1:j]
                if "\n" not in inner:
                    result.append("$" + sanitize_math(inner) + "$")
                    i = j + 1
                    continue
        result.append(text[i])
        i += 1
    return "".join(result)


def fit_images(text: str, base_dir: Path) -> tuple[str, int]:
    """Constrain oversized local images so they stay inside the page area."""
    try:
        from PIL import Image
    except Exception:
        return text, 0

    resized = 0

    def repl(m: re.Match[str]) -> str:
        nonlocal resized
        prefix, src, suffix = m.groups()
        if src.startswith(("http://", "https://", "data:")):
            return m.group(0)
        p = (base_dir / src).resolve()
        if not p.is_file():
            return m.group(0)
        try:
            with Image.open(p) as im:
                px_w, px_h = im.size
        except Exception:
            return m.group(0)
        if px_w <= 0 or px_h <= 0:
            return m.group(0)
        # Pandoc/DOCX otherwise treats 96 DPI pixels as native size.
        w_pt = px_w * 0.75
        h_pt = px_h * 0.75
        scale = min(1.0, MAX_IMG_W_PT / w_pt, MAX_IMG_H_PT / h_pt)
        if scale >= 0.999:
            return m.group(0)
        w_in = w_pt * scale / 72.0
        h_in = h_pt * scale / 72.0
        resized += 1
        return f"{prefix}{src}){{width={w_in:.2f}in height={h_in:.2f}in}}"

    return _IMG_RE.sub(repl, text), resized


def main() -> int:
    if len(sys.argv) != 3:
        print("usage: sanitize_mineru_md.py INPUT.md OUTPUT.md", file=sys.stderr)
        return 2
    src = Path(sys.argv[1])
    dst = Path(sys.argv[2])
    text = src.read_text(encoding="utf-8")
    removed_tags = len(re.findall(r"\\tag\*?\s*\{[^{}]*\}", text))
    sanitized = sanitize_markdown(text)
    sanitized, resized = fit_images(sanitized, src.parent)
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(sanitized, encoding="utf-8")
    print(f"Sanitized MinerU markdown: removed_tags={removed_tags} resized_images={resized} -> {dst}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
