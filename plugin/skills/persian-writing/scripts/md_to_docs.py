#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
md_to_docs.py — Low-token Persian Markdown -> DOCX / PDF middleware.

Turns clean Persian Markdown (with optional YAML frontmatter) into
publication-grade RTL Word (.docx) and PDF (.pdf) documents with proper
Bidi handling, complex-script font mapping (default: B Nazanin),
Persian orthography cleanup, safe baseline thousands commas, non-reversed
dates/numbers, and automatic verification gates.

Usage:
    python md_to_docs.py input.md -o output.docx
    python md_to_docs.py input.md -o output.pdf
    python md_to_docs.py input.md --format both -o report
"""

from __future__ import annotations

import argparse
import html as html_lib
import os
import re
import shutil
import subprocess
import sys
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import docx
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor
import pymupdf
import yaml

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_DIR = SCRIPT_DIR.parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import persian_cleanup as pc  # noqa: E402
import verify_docx as vd  # noqa: E402
import verify_pdf as vp  # noqa: E402

FA_DIGITS = "۰۱۲۳۴۵۶۷۸۹"
EN_DIGITS = "0123456789"
_EN_TO_FA_TRANS = str.maketrans(EN_DIGITS, FA_DIGITS)
_AR_TO_FA_TRANS = str.maketrans("٠١٢٣٤٥٦٧٨٩يكة", "۰۱۲۳۴۵۶۷۸۹یکه")
LRM = "\u200e"
RLM = "\u200f"

THEMES: Dict[str, Dict[str, str]] = {
    "neutral": {
        "heading": "111111",
        "accent": "333333",
        "muted": "555555",
        "border": "CCCCCC",
        "table_head_bg": "F2F2F2",
        "table_alt_bg": "FAFAFA",
        "callout_bg": "F7F7F7",
        "code_bg": "F6F8FA",
        "link": "111111",
    },
    "navy": {
        "heading": "1B365D",
        "accent": "1B365D",
        "muted": "4A5568",
        "border": "CBD5E1",
        "table_head_bg": "EEF2F7",
        "table_alt_bg": "F8FAFC",
        "callout_bg": "F1F5F9",
        "code_bg": "F6F8FA",
        "link": "1D4ED8",
    },
    "emerald": {
        "heading": "0F5132",
        "accent": "198754",
        "muted": "495057",
        "border": "C3E6CB",
        "table_head_bg": "EBF7F0",
        "table_alt_bg": "F8FBF9",
        "callout_bg": "F2FAF5",
        "code_bg": "F6F8FA",
        "link": "0F5132",
    },
}


def _hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def find_font_file(font_name: str) -> Optional[Path]:
    """Locate a TTF font file matching font_name on Windows or bundled assets."""
    target = re.sub(r"[\s\-_]+", "", font_name).lower()
    search_dirs = [
        Path(os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Windows\Fonts")),
        Path(os.path.expandvars(r"%WINDIR%\Fonts")),
        SKILL_DIR / "assets" / "fonts",
    ]
    candidates: List[Path] = []
    for d in search_dirs:
        if not d.exists():
            continue
        for p in d.iterdir():
            if p.suffix.lower() not in (".ttf", ".otf"):
                continue
            stem_norm = re.sub(r"[\s\-_]+", "", p.stem).lower()
            if stem_norm == target or stem_norm == target + "regular":
                return p
            if target in stem_norm:
                candidates.append(p)
    # Prefer Regular over Bold if multiple candidates exist
    for c in candidates:
        if "bold" not in c.stem.lower() and "black" not in c.stem.lower():
            return c
    return candidates[0] if candidates else None


def inspect_font_capabilities(font_name: str) -> Dict[str, bool]:
    """Check key glyph support in the active Persian font."""
    caps = {
        "bullet_2022": False,
        "middot_00b7": True,
        "bullet_2219": True,
        "percent_fa": False,
        "percent_ascii": True,
        "thousands_066c": False,
        "hamza_0654": False,
        "ellipsis_2026": False,
    }
    ttf = find_font_file(font_name)
    if ttf is not None:
        try:
            f = pymupdf.Font(fontfile=str(ttf))
            caps["bullet_2022"] = bool(f.has_glyph(0x2022))
            caps["middot_00b7"] = bool(f.has_glyph(0x00B7))
            caps["bullet_2219"] = bool(f.has_glyph(0x2219))
            caps["percent_fa"] = bool(f.has_glyph(0x066A))
            caps["percent_ascii"] = bool(f.has_glyph(0x0025))
            caps["thousands_066c"] = bool(f.has_glyph(0x066C))
            caps["hamza_0654"] = bool(f.has_glyph(0x0654))
            caps["ellipsis_2026"] = bool(f.has_glyph(0x2026))
            return caps
        except Exception:
            pass
    # Safe defaults for Vazirmatn vs B-series
    if "vazir" in font_name.lower():
        caps["bullet_2022"] = True
        caps["percent_fa"] = True
        caps["thousands_066c"] = True
        caps["hamza_0654"] = True
        caps["ellipsis_2026"] = True
    return caps


# ---------------------------------------------------------------------------
# Persian Text Cleanup & BiDi Run Segmentation
# ---------------------------------------------------------------------------

_PROTECTED_INLINE_RE = re.compile(
    r"(https?://[^\s<>()]+|www\.[^\s<>()]+|"
    r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}|"
    r"(?:[A-Za-z]:\\|/(?:Users|home|etc|var|usr)/)[^\s]+|"
    r"\b[A-Za-z][A-Za-z0-9_./:-]*(?:\s+[A-Za-z0-9_./:-]+)*)"
)

_NUM_SLASH_DASH_RE = re.compile(r"[0-9۰-۹]+(?:[/-][0-9۰-۹]+)+")
_THOUSANDS_RE = re.compile(r"(?<=[0-9۰-۹])[\u066c،,](?=[0-9۰-۹]{3}(?![0-9۰-۹]))")


def _encode_alpha_idx(i: int) -> str:
    """Encode non-negative int using only ASCII letters A-Z so digit conversion never touches placeholders."""
    n = i + 1
    out = ""
    while n:
        n, rem = divmod(n - 1, 26)
        out = chr(ord("A") + rem) + out
    return out


def clean_persian_prose(text: str, do_cleanup: bool, use_fa_digits: bool, caps: Dict[str, bool]) -> str:
    """Clean Persian prose while protecting Latin phrases, URLs, numeric formats, and boundary spaces."""
    if not text:
        return text

    lead_ws = bool(re.match(r"^[ \t]+", text))
    trail_ws = bool(re.search(r"[ \t]+$", text))

    # Stash Latin phrases / URLs / paths so paknevis rules don't touch their punctuation or digits
    stashed: List[str] = []

    def _stash(m: re.Match) -> str:
        raw_tok = m.group(0)
        core = raw_tok.rstrip(".,:;!?-")
        tail = raw_tok[len(core):]
        if not core:
            return raw_tok
        idx = len(stashed)
        stashed.append(core)
        return f"\uE000{_encode_alpha_idx(idx)}\uE001{tail}"

    masked = _PROTECTED_INLINE_RE.sub(_stash, text)
    masked = masked.translate(_AR_TO_FA_TRANS)

    if do_cleanup:
        for step in pc.EDITOR_STEPS:
            if step is pc.fix_ezafe and not caps.get("hamza_0654", False):
                continue
            if step is pc.fix_ellipsis and not caps.get("ellipsis_2026", False):
                continue
            if step is pc.convert_digits and not use_fa_digits:
                continue
            masked = step(masked)

    # Always enforce baseline comma `,` between digits (not high U+066C or mid U+060C)
    masked = _THOUSANDS_RE.sub(",", masked)

    # Avoid fallback glyphs if font lacks U+066A (%)
    if not caps.get("percent_fa", False) and caps.get("percent_ascii", True):
        masked = masked.replace("٪", "%")

    if use_fa_digits:
        masked = masked.translate(_EN_TO_FA_TRANS)

    for i, orig in enumerate(stashed):
        masked = masked.replace(f"\uE000{_encode_alpha_idx(i)}\uE001", orig)

    # Preserve boundary spaces around adjacent inline tokens (code, bold, links)
    masked = masked.strip(" \t")
    if not masked:
        return " " if (lead_ws or trail_ws) else ""
    if lead_ws:
        masked = " " + masked
    if trail_ws:
        masked = masked + " "
    return masked


@dataclass
class InlineNode:
    kind: str  # 'text', 'code', 'link'
    text: str
    bold: bool = False
    italic: bool = False
    strike: bool = False
    url: str = ""


_INLINE_TOKEN_RE = re.compile(
    r"(`[^`]+`)|"                                   # 1: inline code
    r"(\[[^\]]+\]\([^)]+\))|"                       # 2: link
    r"(\*\*\*[^*]+\*\*\*|___[^_]+___)|"             # 3: bold+italic
    r"(\*\*[^*]+\*\*|__[^_]+__)|"                   # 4: bold
    r"(\*[^*\n]+\*|_[^_\n]+_)|"                     # 5: italic
    r"(~~[^~]+~~)"                                  # 6: strikethrough
)


def parse_inlines(
    raw: str,
    do_cleanup: bool,
    use_fa_digits: bool,
    caps: Dict[str, bool],
    bold: bool = False,
    italic: bool = False,
    strike: bool = False,
) -> List[InlineNode]:
    """Parse inline Markdown into InlineNodes, applying Persian cleanup only to prose."""
    nodes: List[InlineNode] = []
    pos = 0
    for m in _INLINE_TOKEN_RE.finditer(raw):
        if m.start() > pos:
            chunk = clean_persian_prose(raw[pos:m.start()], do_cleanup, use_fa_digits, caps)
            if chunk:
                nodes.append(InlineNode("text", chunk, bold=bold, italic=italic, strike=strike))
        if m.group(1):  # `code`
            nodes.append(InlineNode("code", m.group(1)[1:-1], bold=bold))
        elif m.group(2):  # [label](url)
            lm = re.match(r"^\[([^\]]+)\]\(([^)]+)\)$", m.group(2))
            if lm:
                lbl = clean_persian_prose(lm.group(1), do_cleanup, use_fa_digits, caps)
                nodes.append(InlineNode("link", lbl, bold=bold, italic=italic, url=lm.group(2).strip()))
        elif m.group(3):  # ***...***
            inner = m.group(3)[3:-3]
            nodes.extend(parse_inlines(inner, do_cleanup, use_fa_digits, caps, True, True, strike))
        elif m.group(4):  # **...**
            inner = m.group(4)[2:-2]
            nodes.extend(parse_inlines(inner, do_cleanup, use_fa_digits, caps, True, italic, strike))
        elif m.group(5):  # *...*
            inner = m.group(5)[1:-1]
            nodes.extend(parse_inlines(inner, do_cleanup, use_fa_digits, caps, bold, True, strike))
        elif m.group(6):  # ~~...~~
            inner = m.group(6)[2:-2]
            nodes.extend(parse_inlines(inner, do_cleanup, use_fa_digits, caps, bold, italic, True))
        pos = m.end()

    if pos < len(raw):
        chunk = clean_persian_prose(raw[pos:], do_cleanup, use_fa_digits, caps)
        if chunk:
            nodes.append(InlineNode("text", chunk, bold=bold, italic=italic, strike=strike))
    return nodes


_BIDI_SEGMENT_RE = re.compile(
    r"(https?://[^\s<>()]+|www\.[^\s<>()]+|"
    r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}|"
    r"[A-Za-z][A-Za-z0-9_./\\:+-]*(?:\s+[A-Za-z0-9_./\\:+-]+)*|"
    r"[0-9۰-۹]+(?:[/-][0-9۰-۹]+)+)"
)


def split_bidi_runs(text: str) -> List[Tuple[str, str]]:
    """Split a text string into ('rtl' | 'ltr' | 'ltr_num', segment) tuples.

    - 'ltr': English words, URLs, emails, paths (uses latin_font, w:rtl=0)
    - 'ltr_num': Dates/ratios like ۱۴۰۵/۰۹/۰۸ or ۱۲/۵ (uses Persian font, w:rtl=0 + LRM)
    - 'rtl': Persian text and standalone numbers (uses Persian font, w:rtl=1)
    """
    out: List[Tuple[str, str]] = []
    pos = 0
    for m in _BIDI_SEGMENT_RE.finditer(text):
        if m.start() > pos:
            out.append(("rtl", text[pos:m.start()]))
        raw_seg = m.group(0)
        core = raw_seg.rstrip(".,:;!?-")
        tail = raw_seg[len(core):]
        if core:
            if re.search(r"[A-Za-z]", core):
                out.append(("ltr", core))
            else:
                out.append(("ltr_num", core))
        if tail:
            out.append(("rtl", tail))
        pos = m.end()
    if pos < len(text):
        out.append(("rtl", text[pos:]))
    return out


# ---------------------------------------------------------------------------
# Block-level Markdown Parser
# ---------------------------------------------------------------------------

@dataclass
class Block:
    kind: str
    data: Dict[str, Any] = field(default_factory=dict)


_LIST_ITEM_RE = re.compile(r"^([ \t]*)(?:([-*+])|([0-9۰-۹]+)[.)])[ \t]+(.*)$")
_HEADING_RE = re.compile(r"^(#{1,6})[ \t]+(.+?)(?:[ \t]+#*)?$")
_HR_RE = re.compile(r"^[ \t]{0,3}([-*_])(?:\s*\1){2,}\s*$")
_CALLOUT_RE = re.compile(r"^\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*(.*)$", re.I)


def parse_frontmatter(md_text: str) -> Tuple[Dict[str, Any], str]:
    """Extract YAML frontmatter if present at top of file."""
    text = md_text.lstrip("\ufeff")
    if text.startswith("---\n") or text.startswith("---\r\n"):
        lines = text.splitlines(keepends=True)
        for idx in range(1, len(lines)):
            if lines[idx].strip() == "---":
                fm_raw = "".join(lines[1:idx])
                body = "".join(lines[idx + 1 :])
                meta = yaml.safe_load(fm_raw) or {}
                if not isinstance(meta, dict):
                    meta = {}
                return meta, body
    return {}, text


def _is_table_sep(line: str) -> bool:
    s = line.strip()
    if "|" not in s:
        return False
    cells = [c.strip() for c in s.strip("|").split("|")]
    return bool(cells) and all(re.fullmatch(r":?-{3,}:?", c) for c in cells)


def _split_table_row(line: str) -> List[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [c.strip() for c in s.split("|")]


def parse_markdown(
    body: str, do_cleanup: bool, use_fa_digits: bool, caps: Dict[str, bool]
) -> List[Block]:
    lines = body.splitlines()
    blocks: List[Block] = []
    i = 0
    n = len(lines)

    while i < n:
        line = lines[i]
        stripped = line.strip()

        if not stripped:
            i += 1
            continue

        # Explicit page break
        if stripped in ("<!-- pagebreak -->", "\\newpage"):
            blocks.append(Block("pagebreak"))
            i += 1
            continue

        # Fenced code block
        fence_m = re.match(r"^[ \t]*(`{3,}|~{3,})(.*)$", line)
        if fence_m:
            fence = fence_m.group(1)
            lang = fence_m.group(2).strip()
            code_lines: List[str] = []
            i += 1
            while i < n and not lines[i].strip().startswith(fence[0] * len(fence)):
                code_lines.append(lines[i])
                i += 1
            i += 1  # consume closing fence
            blocks.append(Block("code_block", {"lang": lang, "code": "\n".join(code_lines)}))
            continue

        # Heading
        hm = _HEADING_RE.match(stripped)
        if hm:
            lvl = len(hm.group(1))
            inlines = parse_inlines(hm.group(2).strip(), do_cleanup, use_fa_digits, caps)
            blocks.append(Block("heading", {"level": lvl, "inlines": inlines, "raw": hm.group(2).strip()}))
            i += 1
            continue

        # Horizontal rule
        if _HR_RE.match(line):
            blocks.append(Block("hr"))
            i += 1
            continue

        # Image block ![alt](path)
        im = re.match(r"^!\[([^\]]*)\]\(([^)]+)\)$", stripped)
        if im:
            alt = clean_persian_prose(im.group(1).strip(), do_cleanup, use_fa_digits, caps)
            blocks.append(Block("image", {"alt": alt, "src": im.group(2).strip()}))
            i += 1
            continue

        # GFM Table
        if "|" in line and i + 1 < n and _is_table_sep(lines[i + 1]):
            headers_raw = _split_table_row(line)
            sep_cells = _split_table_row(lines[i + 1])
            aligns = []
            for sc in sep_cells:
                if sc.startswith(":") and sc.endswith(":"):
                    aligns.append("center")
                elif sc.endswith(":"):
                    aligns.append("end")
                else:
                    aligns.append("start")
            i += 2
            rows_raw: List[List[str]] = []
            while i < n and "|" in lines[i] and lines[i].strip():
                rows_raw.append(_split_table_row(lines[i]))
                i += 1
            headers = [parse_inlines(c, do_cleanup, use_fa_digits, caps) for c in headers_raw]
            rows = [
                [parse_inlines(c, do_cleanup, use_fa_digits, caps) for c in r]
                for r in rows_raw
            ]
            blocks.append(Block("table", {"headers": headers, "aligns": aligns, "rows": rows}))
            continue

        # Blockquote / Callout
        if stripped.startswith(">"):
            q_lines: List[str] = []
            while i < n and lines[i].strip().startswith(">"):
                q_lines.append(re.sub(r"^[ \t]*>[ \t]?", "", lines[i]))
                i += 1
            callout_kind = None
            if q_lines:
                cm = _CALLOUT_RE.match(q_lines[0].strip())
                if cm:
                    callout_kind = cm.group(1).upper()
                    rest = cm.group(2).strip()
                    q_lines = ([rest] if rest else []) + q_lines[1:]
            q_paras: List[List[InlineNode]] = []
            buf: List[str] = []
            for ql in q_lines:
                if not ql.strip():
                    if buf:
                        q_paras.append(parse_inlines(" ".join(buf), do_cleanup, use_fa_digits, caps))
                        buf = []
                else:
                    buf.append(ql.strip())
            if buf:
                q_paras.append(parse_inlines(" ".join(buf), do_cleanup, use_fa_digits, caps))
            blocks.append(Block("blockquote", {"callout": callout_kind, "paras": q_paras}))
            continue

        # List (bullet or ordered, including Persian numerals ۱.)
        lm = _LIST_ITEM_RE.match(line)
        if lm:
            items: List[Dict[str, Any]] = []
            counters: Dict[int, int] = {}
            while i < n:
                m_item = _LIST_ITEM_RE.match(lines[i])
                if not m_item:
                    # Allow indented continuation line inside current list item
                    if lines[i].strip() and (lines[i].startswith("  ") or lines[i].startswith("\t")) and items:
                        cont = parse_inlines(lines[i].strip(), do_cleanup, use_fa_digits, caps)
                        items[-1]["inlines"].append(InlineNode("text", " "))
                        items[-1]["inlines"].extend(cont)
                        i += 1
                        continue
                    break
                indent_str, bullet_ch, num_str, content = m_item.groups()
                level = min(2, len(indent_str.replace("\t", "  ")) // 2)
                ordered = num_str is not None
                if ordered:
                    counters[level] = counters.get(level, 0) + 1
                    # Reset deeper levels
                    for k in list(counters):
                        if k > level:
                            del counters[k]
                    num_val = counters[level]
                else:
                    num_val = 0
                # Consume wrapped continuation lines
                parts = [content.strip()]
                i += 1
                while i < n and lines[i].strip() and not _LIST_ITEM_RE.match(lines[i]) and not _HEADING_RE.match(lines[i].strip()) and not lines[i].strip().startswith((">", "```", "---")) and ("|" not in lines[i]):
                    if lines[i].startswith("  ") or lines[i].startswith("\t") or not lines[i].strip().startswith(("-", "*", "+")):
                        if lines[i].startswith("  ") or lines[i].startswith("\t"):
                            parts.append(lines[i].strip())
                            i += 1
                            continue
                    break
                items.append({
                    "level": level,
                    "ordered": ordered,
                    "num": num_val,
                    "inlines": parse_inlines(" ".join(parts), do_cleanup, use_fa_digits, caps),
                })
            blocks.append(Block("list", {"items": items}))
            continue

        # Paragraph
        p_lines = [stripped]
        i += 1
        while i < n:
            nxt = lines[i]
            ns = nxt.strip()
            if (
                not ns
                or _HEADING_RE.match(ns)
                or _HR_RE.match(nxt)
                or _LIST_ITEM_RE.match(nxt)
                or ns.startswith((">", "```", "~~~", "<!-- pagebreak -->", "\\newpage"))
                or re.match(r"^!\[[^\]]*\]\([^)]+\)$", ns)
                or ("|" in nxt and i + 1 < n and _is_table_sep(lines[i + 1]))
            ):
                break
            p_lines.append(ns)
            i += 1
        blocks.append(Block("paragraph", {"inlines": parse_inlines(" ".join(p_lines), do_cleanup, use_fa_digits, caps)}))

    # Drop trailing hr/pagebreak
    while blocks and blocks[-1].kind in ("hr", "pagebreak"):
        blocks.pop()
    return blocks


# ---------------------------------------------------------------------------
# DOCX Builder (OOXML RTL + Bidi + Complex Script Font Safe)
# ---------------------------------------------------------------------------

def _set_rfonts(rPr: Any, latin_font: str, cs_font: str) -> None:
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rPr.append(rf)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if qn(attr) in rf.attrib:
            del rf.attrib[qn(attr)]
    rf.set(qn("w:ascii"), latin_font)
    rf.set(qn("w:hAnsi"), latin_font)
    rf.set(qn("w:eastAsia"), cs_font)
    rf.set(qn("w:cs"), cs_font)


def _set_bidi_para(p: Any, align: str = "start") -> None:
    pPr = p._p.get_or_add_pPr()
    if pPr.find(qn("w:bidi")) is None:
        bidi = OxmlElement("w:bidi")
        bidi.set(qn("w:val"), "1")
        pPr.append(bidi)
    jc = pPr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        pPr.append(jc)
    jc.set(qn("w:val"), align)


def _set_keep_next(p: Any) -> None:
    pPr = p._p.get_or_add_pPr()
    if pPr.find(qn("w:keepNext")) is None:
        pPr.append(OxmlElement("w:keepNext"))
    if pPr.find(qn("w:keepLines")) is None:
        pPr.append(OxmlElement("w:keepLines"))


def _add_styled_run(
    p: Any,
    text: str,
    cs_font: str,
    latin_font: str,
    size_pt: float,
    bold: bool = False,
    italic: bool = False,
    strike: bool = False,
    color_hex: Optional[str] = None,
    rtl: bool = True,
    shading_hex: Optional[str] = None,
) -> Any:
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic if not rtl else False
    run.font.strike = strike
    run.font.size = Pt(size_pt)
    if color_hex:
        run.font.color.rgb = _hex_to_rgb(color_hex)

    rPr = run._r.get_or_add_rPr()
    _set_rfonts(rPr, latin_font, cs_font)

    rtl_el = rPr.find(qn("w:rtl"))
    if rtl_el is None:
        rtl_el = OxmlElement("w:rtl")
        rPr.append(rtl_el)
    if rtl:
        if qn("w:val") in rtl_el.attrib:
            del rtl_el.attrib[qn("w:val")]
    else:
        rtl_el.set(qn("w:val"), "0")
        lg = rPr.find(qn("w:lang"))
        if lg is None:
            lg = OxmlElement("w:lang")
            rPr.append(lg)
        lg.set(qn("w:val"), "en-US")

    szCs = rPr.find(qn("w:szCs"))
    if szCs is None:
        szCs = OxmlElement("w:szCs")
        rPr.append(szCs)
    szCs.set(qn("w:val"), str(int(round(size_pt * 2))))

    if bold and rtl and rPr.find(qn("w:bCs")) is None:
        rPr.append(OxmlElement("w:bCs"))

    if shading_hex:
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{shading_hex}"/>')
        rPr.append(shd)
    return run


def _emit_inlines_docx(
    p: Any,
    inlines: List[InlineNode],
    cs_font: str,
    latin_font: str,
    code_font: str,
    size_pt: float,
    theme: Dict[str, str],
    base_color: Optional[str] = None,
    force_bold: bool = False,
) -> None:
    for node in inlines:
        is_bold = force_bold or node.bold
        if node.kind == "code":
            _add_styled_run(
                p,
                f"{LRM}{node.text}{LRM}",
                cs_font=cs_font,
                latin_font=code_font,
                size_pt=max(9.0, size_pt - 2.0),
                bold=is_bold,
                color_hex="1F2937",
                rtl=False,
                shading_hex=theme["code_bg"],
            )
        elif node.kind == "link":
            col = theme["link"] if theme["link"] != "111111" else (base_color or "111111")
            for kind, seg in split_bidi_runs(node.text):
                if kind == "ltr":
                    r = _add_styled_run(
                        p, f"{LRM}{seg}{LRM}", cs_font, latin_font,
                        max(9.5, size_pt - 1.0 if "nazanin" in cs_font.lower() else size_pt),
                        bold=is_bold, color_hex=col, rtl=False,
                    )
                elif kind == "ltr_num":
                    r = _add_styled_run(
                        p, f"{LRM}{seg}{LRM}", cs_font, cs_font, size_pt,
                        bold=is_bold, color_hex=col, rtl=False,
                    )
                else:
                    r = _add_styled_run(
                        p, seg, cs_font, latin_font, size_pt,
                        bold=is_bold, color_hex=col, rtl=True,
                    )
                r.underline = True
        else:
            for kind, seg in split_bidi_runs(node.text):
                if kind == "ltr":
                    l_size = max(9.5, size_pt - 1.5 if "nazanin" in cs_font.lower() else size_pt)
                    _add_styled_run(
                        p, f"{LRM}{seg}{LRM}", cs_font, latin_font, l_size,
                        bold=is_bold, italic=node.italic, strike=node.strike,
                        color_hex=base_color, rtl=False,
                    )
                elif kind == "ltr_num":
                    _add_styled_run(
                        p, f"{LRM}{seg}{LRM}", cs_font, cs_font, size_pt,
                        bold=is_bold, strike=node.strike,
                        color_hex=base_color, rtl=False,
                    )
                else:
                    _add_styled_run(
                        p, seg, cs_font, latin_font, size_pt,
                        bold=is_bold, strike=node.strike,
                        color_hex=base_color, rtl=True,
                    )


def _persianize_docx_styles(
    doc: docx.Document,
    cs_font: str,
    heading_font: str,
    latin_font: str,
    body_size: float,
    line_spacing: float,
    theme: Dict[str, str],
) -> None:
    st = doc.styles["Normal"]
    st.font.size = Pt(body_size)
    st.font.color.rgb = _hex_to_rgb("111111")
    st.paragraph_format.line_spacing = line_spacing
    st.paragraph_format.space_after = Pt(6)
    st.paragraph_format.space_before = Pt(0)

    rPr = st.element.get_or_add_rPr()
    _set_rfonts(rPr, latin_font, cs_font)
    if rPr.find(qn("w:rtl")) is None:
        rPr.append(OxmlElement("w:rtl"))
    szCs = rPr.find(qn("w:szCs")) or OxmlElement("w:szCs")
    if szCs.getparent() is None:
        rPr.append(szCs)
    szCs.set(qn("w:val"), str(int(round(body_size * 2))))
    lg = rPr.find(qn("w:lang")) or OxmlElement("w:lang")
    if lg.getparent() is None:
        rPr.append(lg)
    lg.set(qn("w:val"), "en-US")
    lg.set(qn("w:bidi"), "fa-IR")

    pPr = st.element.get_or_add_pPr()
    if pPr.find(qn("w:bidi")) is None:
        pPr.append(OxmlElement("w:bidi"))

    # Also override docDefaults in styles.xml so tables/spacers never inherit Calibri
    doc_defaults = doc.styles.element.find(qn("w:docDefaults"))
    if doc_defaults is not None:
        rpr_def = doc_defaults.find(qn("w:rPrDefault"))
        if rpr_def is not None:
            rpr_el = rpr_def.find(qn("w:rPr"))
            if rpr_el is None:
                rpr_el = OxmlElement("w:rPr")
                rpr_def.append(rpr_el)
            _set_rfonts(rpr_el, latin_font, cs_font)
            sz_def = rpr_el.find(qn("w:szCs"))
            if sz_def is None:
                sz_def = OxmlElement("w:szCs")
                rpr_el.append(sz_def)
            sz_def.set(qn("w:val"), str(int(round(body_size * 2))))

    for sname in ("Table Normal", "Table Grid"):
        try:
            tst = doc.styles[sname]
            tr = tst.element.get_or_add_rPr()
            _set_rfonts(tr, latin_font, cs_font)
        except KeyError:
            pass

    for i in range(1, 7):
        try:
            h = doc.styles[f"Heading {i}"]
        except KeyError:
            continue
        h.font.color.rgb = _hex_to_rgb(theme["heading"])
        hr = h.element.get_or_add_rPr()
        _set_rfonts(hr, latin_font, heading_font)
        if hr.find(qn("w:rtl")) is None:
            hr.append(OxmlElement("w:rtl"))
        if hr.find(qn("w:bCs")) is None:
            hr.append(OxmlElement("w:bCs"))
        hp = h.element.get_or_add_pPr()
        if hp.find(qn("w:bidi")) is None:
            hp.append(OxmlElement("w:bidi"))


def _add_word_field(p: Any, field_name: str, font_name: str, size_pt: float, color_hex: str) -> None:
    def _mk_rPr() -> Any:
        rPr = OxmlElement("w:rPr")
        _set_rfonts(rPr, font_name, font_name)
        rPr.append(OxmlElement("w:rtl"))
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), str(int(round(size_pt * 2))))
        rPr.append(sz)
        szCs = OxmlElement("w:szCs")
        szCs.set(qn("w:val"), str(int(round(size_pt * 2))))
        rPr.append(szCs)
        lg = OxmlElement("w:lang")
        lg.set(qn("w:bidi"), "fa-IR")
        rPr.append(lg)
        col = OxmlElement("w:color")
        col.set(qn("w:val"), color_hex)
        rPr.append(col)
        return rPr

    for ftype in ("begin", "instr", "separate", "placeholder", "end"):
        r = p.add_run()
        r._r.insert(0, _mk_rPr())
        if ftype == "begin":
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), "begin")
            r._r.append(fc)
        elif ftype == "instr":
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = f" {field_name} "
            r._r.append(it)
        elif ftype == "separate":
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), "separate")
            r._r.append(fc)
        elif ftype == "placeholder":
            r.text = "۱"
        else:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), "end")
            r._r.append(fc)


def _set_cell_borders(cell: Any, color: str = "CCCCCC", sz: str = "4", only_right: bool = False) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    if only_right:
        xml = (
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
            f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f"</w:tcBorders>"
        )
    else:
        xml = (
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
            f"</w:tcBorders>"
        )
    tcPr.append(parse_xml(xml))


def _set_cell_margins(cell: Any, top: int = 100, bottom: int = 100, left: int = 140, right: int = 140) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    xml = (
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f"</w:tcMar>"
    )
    tcPr.append(parse_xml(xml))


def _set_cell_shading(cell: Any, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>'))


def _set_table_full_width_and_bidi(table: Any, rtl: bool = True) -> None:
    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), "5000")
    tblW.set(qn("w:type"), "pct")
    if rtl and tblPr.find(qn("w:bidiVisual")) is None:
        tblPr.append(OxmlElement("w:bidiVisual"))


def _configure_section_page(
    section: Any,
    header_text: str,
    footer_text: str,
    page_numbers: bool,
    cs_font: str,
    latin_font: str,
    theme: Dict[str, str],
    suppress_first: bool = False,
) -> None:
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.right_margin = Cm(2.2)
    section.left_margin = Cm(2.2)
    section.different_first_page_header_footer = suppress_first
    sectPr = section._sectPr
    if sectPr.find(qn("w:bidi")) is None:
        sectPr.insert(0, OxmlElement("w:bidi"))

    # Header
    if header_text:
        hp = section.header.paragraphs[0]
        _set_bidi_para(hp, "start")
        hp.paragraph_format.space_after = Pt(4)
        pPr = hp._p.get_or_add_pPr()
        pPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="4" w:color="{theme["border"]}"/></w:pBdr>'))
        for kind, seg in split_bidi_runs(header_text):
            _add_styled_run(
                hp,
                f"{LRM}{seg}{LRM}" if kind != "rtl" else seg,
                cs_font,
                latin_font if kind == "ltr" else cs_font,
                10.0,
                color_hex=theme["muted"],
                rtl=(kind == "rtl"),
            )

    # Footer
    if page_numbers or footer_text:
        fp = section.footer.paragraphs[0]
        _set_bidi_para(fp, "center")
        fp.paragraph_format.space_before = Pt(4)
        if footer_text:
            for kind, seg in split_bidi_runs(footer_text):
                _add_styled_run(
                    fp,
                    f"{LRM}{seg}{LRM}" if kind != "rtl" else seg,
                    cs_font,
                    latin_font if kind == "ltr" else cs_font,
                    10.0,
                    color_hex=theme["muted"],
                    rtl=(kind == "rtl"),
                )
            if page_numbers:
                _add_styled_run(fp, "  ·  ", cs_font, cs_font, 10.0, color_hex=theme["muted"], rtl=True)
        if page_numbers:
            _add_styled_run(fp, "صفحه ", cs_font, cs_font, 10.0, color_hex=theme["muted"], rtl=True)
            _add_word_field(fp, "PAGE", cs_font, 10.0, theme["muted"])
            _add_styled_run(fp, " از ", cs_font, cs_font, 10.0, color_hex=theme["muted"], rtl=True)
            _add_word_field(fp, "NUMPAGES", cs_font, 10.0, theme["muted"])


def build_docx(
    blocks: List[Block],
    meta: Dict[str, Any],
    out_path: Path,
    base_dir: Path,
    caps: Dict[str, bool],
) -> None:
    cs_font = str(meta["font"])
    heading_font = str(meta["heading_font"])
    latin_font = str(meta["latin_font"])
    code_font = str(meta["code_font"])
    body_size = float(meta["size"])
    line_spacing = float(meta["line_spacing"])
    justify = bool(meta["justify"])
    theme = THEMES.get(str(meta["theme"]).lower(), THEMES["neutral"])
    body_align = "both" if justify else "start"

    doc = docx.Document()
    _persianize_docx_styles(doc, cs_font, heading_font, latin_font, body_size, line_spacing, theme)

    title = str(meta.get("title", "")).strip()
    subtitle = str(meta.get("subtitle", "")).strip()
    author = str(meta.get("author", "")).strip()
    date_str = str(meta.get("date", "")).strip()
    title_page = bool(meta.get("title_page", False))
    header_text = str(meta.get("header", "")).strip()
    footer_text = str(meta.get("footer", "")).strip()
    page_numbers = bool(meta.get("page_numbers", True))

    # Optional dedicated cover page
    if title_page and title:
        cover_sec = doc.sections[0]
        _configure_section_page(cover_sec, "", "", False, cs_font, latin_font, theme, suppress_first=True)
        sp = doc.add_paragraph()
        _set_bidi_para(sp, "center")
        sp.paragraph_format.space_before = Pt(120)
        sp.paragraph_format.space_after = Pt(12)
        _emit_inlines_docx(
            sp,
            [InlineNode("text", title, bold=True)],
            heading_font,
            latin_font,
            code_font,
            body_size + 10.0,
            theme,
            base_color=theme["heading"],
            force_bold=True,
        )
        if subtitle:
            subp = doc.add_paragraph()
            _set_bidi_para(subp, "center")
            subp.paragraph_format.space_after = Pt(24)
            _emit_inlines_docx(
                subp,
                [InlineNode("text", subtitle)],
                cs_font,
                latin_font,
                code_font,
                body_size + 2.0,
                theme,
                base_color=theme["muted"],
            )
        meta_parts = [x for x in (author, date_str) if x]
        if meta_parts:
            mp = doc.add_paragraph()
            _set_bidi_para(mp, "center")
            mp.paragraph_format.space_before = Pt(36)
            _emit_inlines_docx(
                mp,
                [InlineNode("text", "  ·  ".join(meta_parts))],
                cs_font,
                latin_font,
                code_font,
                body_size,
                theme,
                base_color=theme["muted"],
            )
        body_sec = doc.add_section()
        _configure_section_page(body_sec, header_text, footer_text, page_numbers, cs_font, latin_font, theme)
    else:
        _configure_section_page(doc.sections[0], header_text, footer_text, page_numbers, cs_font, latin_font, theme)
        if title:
            tp = doc.add_paragraph()
            _set_bidi_para(tp, "start")
            _set_keep_next(tp)
            tp.paragraph_format.space_before = Pt(0)
            tp.paragraph_format.space_after = Pt(6 if (subtitle or author or date_str) else 12)
            _emit_inlines_docx(
                tp,
                [InlineNode("text", title, bold=True)],
                heading_font,
                latin_font,
                code_font,
                body_size + 7.0,
                theme,
                base_color=theme["heading"],
                force_bold=True,
            )
            if subtitle:
                sp = doc.add_paragraph()
                _set_bidi_para(sp, "start")
                _set_keep_next(sp)
                sp.paragraph_format.space_after = Pt(4)
                _emit_inlines_docx(
                    sp,
                    [InlineNode("text", subtitle)],
                    cs_font,
                    latin_font,
                    code_font,
                    body_size + 1.0,
                    theme,
                    base_color=theme["muted"],
                )
            meta_parts = [x for x in (author, date_str) if x]
            if meta_parts:
                mp = doc.add_paragraph()
                _set_bidi_para(mp, "start")
                mp.paragraph_format.space_after = Pt(12)
                mp._p.get_or_add_pPr().append(
                    parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="6" w:color="{theme["border"]}"/></w:pBdr>')
                )
                _emit_inlines_docx(
                    mp,
                    [InlineNode("text", "  ·  ".join(meta_parts))],
                    cs_font,
                    latin_font,
                    code_font,
                    max(10.0, body_size - 1.5),
                    theme,
                    base_color=theme["muted"],
                )
            elif not subtitle:
                tp._p.get_or_add_pPr().append(
                    parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="6" w:color="{theme["border"]}"/></w:pBdr>')
                )

    # Optional structured TOC
    if meta.get("toc"):
        headings = [b for b in blocks if b.kind == "heading" and b.data["level"] <= 3]
        if headings:
            tbl = doc.add_table(rows=1, cols=1)
            _set_table_full_width_and_bidi(tbl, rtl=True)
            row = tbl.rows[0]
            row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
            cell = row.cells[0]
            _set_cell_borders(cell, color=theme["border"], sz="4", only_right=False)
            _set_cell_margins(cell, top=120, bottom=120, left=180, right=180)
            _set_cell_shading(cell, theme["callout_bg"])
            hp = cell.paragraphs[0]
            _set_bidi_para(hp, "start")
            _set_keep_next(hp)
            hp.paragraph_format.space_after = Pt(6)
            _add_styled_run(hp, "فهرست مطالب", heading_font, latin_font, body_size + 1.5, bold=True, color_hex=theme["heading"], rtl=True)
            for hb in headings:
                lvl = hb.data["level"]
                lp = cell.add_paragraph()
                _set_bidi_para(lp, "start")
                start_twips = int(round(260 + (lvl - 1) * 320))
                lpPr = lp._p.get_or_add_pPr()
                lpPr.append(parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="start" w:pos="{start_twips}"/></w:tabs>'))
                lpPr.append(parse_xml(f'<w:ind {nsdecls("w")} w:start="{start_twips}" w:hanging="240"/>'))
                lp.paragraph_format.space_after = Pt(2)
                lp.paragraph_format.line_spacing = 1.25
                if caps.get("bullet_2022"):
                    _add_styled_run(lp, "•\t", cs_font, cs_font, body_size - 0.5, color_hex=theme["muted"], rtl=True)
                else:
                    _add_styled_run(lp, "•\t", cs_font, latin_font, max(9.5, body_size - 2.5), color_hex=theme["muted"], rtl=False)
                _emit_inlines_docx(lp, hb.data["inlines"], cs_font, latin_font, code_font, body_size - 0.5, theme, force_bold=(lvl == 1))
            gap = doc.add_paragraph()
            _set_bidi_para(gap, "start")
            gap.paragraph_format.space_after = Pt(4)

    # Emit blocks
    h_sizes = {1: body_size + 4.5, 2: body_size + 2.5, 3: body_size + 1.0, 4: body_size + 0.5, 5: body_size, 6: body_size}
    for b in blocks:
        if b.kind == "pagebreak":
            doc.add_page_break()

        elif b.kind == "hr":
            p = doc.add_paragraph()
            _set_bidi_para(p, "start")
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(8)
            p._p.get_or_add_pPr().append(
                parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="1" w:color="{theme["border"]}"/></w:pBdr>')
            )

        elif b.kind == "heading":
            lvl = b.data["level"]
            p = doc.add_paragraph()
            _set_bidi_para(p, "start")
            _set_keep_next(p)
            p.paragraph_format.space_before = Pt(14 if lvl == 1 else (11 if lvl == 2 else 8))
            p.paragraph_format.space_after = Pt(5 if lvl <= 2 else 3)
            p.paragraph_format.line_spacing = 1.25
            _emit_inlines_docx(
                p,
                b.data["inlines"],
                heading_font,
                latin_font,
                code_font,
                h_sizes.get(lvl, body_size),
                theme,
                base_color=theme["heading"],
                force_bold=True,
            )

        elif b.kind == "paragraph":
            p = doc.add_paragraph()
            _set_bidi_para(p, body_align)
            p.paragraph_format.line_spacing = line_spacing
            p.paragraph_format.space_after = Pt(6)
            _emit_inlines_docx(p, b.data["inlines"], cs_font, latin_font, code_font, body_size, theme)

        elif b.kind == "list":
            for item in b.data["items"]:
                p = doc.add_paragraph()
                _set_bidi_para(p, body_align)
                p.paragraph_format.line_spacing = line_spacing
                p.paragraph_format.space_after = Pt(3)
                start_twips = int(round(360 + 380 * item["level"]))
                hang_twips = 280
                pPr = p._p.get_or_add_pPr()
                pPr.append(parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="start" w:pos="{start_twips}"/></w:tabs>'))
                pPr.append(parse_xml(f'<w:ind {nsdecls("w")} w:start="{start_twips}" w:hanging="{hang_twips}"/>'))
                if item["ordered"]:
                    num_fa = str(item["num"]).translate(_EN_TO_FA_TRANS)
                    _add_styled_run(p, f"{num_fa}.\t", cs_font, cs_font, body_size, bold=True, rtl=True)
                else:
                    if caps.get("bullet_2022"):
                        _add_styled_run(p, "•\t", cs_font, cs_font, body_size, rtl=True)
                    else:
                        # Use Times New Roman U+2022 bullet cleanly without pulling DejaVu/OpenSymbol
                        _add_styled_run(p, "•\t", cs_font, latin_font, max(10.0, body_size - 2.0), rtl=False)
                _emit_inlines_docx(p, item["inlines"], cs_font, latin_font, code_font, body_size, theme)

        elif b.kind == "blockquote":
            tbl = doc.add_table(rows=1, cols=1)
            _set_table_full_width_and_bidi(tbl, rtl=True)
            row = tbl.rows[0]
            row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
            cell = row.cells[0]
            _set_cell_borders(cell, color=theme["accent"], sz="18", only_right=True)
            _set_cell_margins(cell, top=90, bottom=90, left=140, right=180)
            _set_cell_shading(cell, theme["callout_bg"])
            paras = b.data["paras"] or [[InlineNode("text", "")]]
            callout = b.data.get("callout")
            first_para = True
            if callout:
                labels = {"NOTE": "نکته", "TIP": "پیشنهاد", "IMPORTANT": "مهم", "WARNING": "هشدار", "CAUTION": "احتیاط"}
                cp = cell.paragraphs[0]
                _set_bidi_para(cp, "start")
                _set_keep_next(cp)
                cp.paragraph_format.space_after = Pt(3)
                _add_styled_run(cp, labels.get(callout, callout) + ":", cs_font, latin_font, body_size, bold=True, color_hex=theme["accent"], rtl=True)
                first_para = False
            for idx, qinlines in enumerate(paras):
                qp = cell.paragraphs[0] if (first_para and idx == 0) else cell.add_paragraph()
                _set_bidi_para(qp, body_align)
                qp.paragraph_format.line_spacing = line_spacing
                qp.paragraph_format.space_after = Pt(2 if idx < len(paras) - 1 else 0)
                _emit_inlines_docx(qp, qinlines, cs_font, latin_font, code_font, body_size - 0.5, theme, base_color="222222")
            sp = doc.add_paragraph()
            _set_bidi_para(sp, "start")
            sp.paragraph_format.space_after = Pt(4)

        elif b.kind == "code_block":
            tbl = doc.add_table(rows=1, cols=1)
            _set_table_full_width_and_bidi(tbl, rtl=False)
            row = tbl.rows[0]
            if b.data["code"].count("\n") <= 35:
                row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
            cell = row.cells[0]
            _set_cell_borders(cell, color=theme["border"], sz="4", only_right=False)
            _set_cell_margins(cell, top=100, bottom=100, left=150, right=150)
            _set_cell_shading(cell, theme["code_bg"])
            code_lines = b.data["code"].splitlines() or [""]
            for c_idx, cline in enumerate(code_lines):
                cp = cell.paragraphs[0] if c_idx == 0 else cell.add_paragraph()
                pPr = cp._p.get_or_add_pPr()
                bidi_el = OxmlElement("w:bidi")
                bidi_el.set(qn("w:val"), "0")
                pPr.append(bidi_el)
                jc = OxmlElement("w:jc")
                jc.set(qn("w:val"), "left")
                pPr.append(jc)
                cp.paragraph_format.line_spacing = 1.15
                cp.paragraph_format.space_after = Pt(0)
                _add_styled_run(
                    cp,
                    cline if cline else " ",
                    cs_font=code_font,
                    latin_font=code_font,
                    size_pt=9.5,
                    color_hex="1F2937",
                    rtl=False,
                )
            sp = doc.add_paragraph()
            _set_bidi_para(sp, "start")
            sp.paragraph_format.space_after = Pt(4)

        elif b.kind == "table":
            headers = b.data["headers"]
            aligns = b.data["aligns"]
            rows = b.data["rows"]
            ncols = max(len(headers), max((len(r) for r in rows), default=0))
            if ncols == 0:
                continue
            tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
            _set_table_full_width_and_bidi(tbl, rtl=True)

            # Header row
            hdr_row = tbl.rows[0]
            trPr = hdr_row._tr.get_or_add_trPr()
            tblHeader = OxmlElement("w:tblHeader")
            tblHeader.set(qn("w:val"), "true")
            trPr.append(tblHeader)
            trPr.append(OxmlElement("w:cantSplit"))

            for c_idx in range(ncols):
                cell = hdr_row.cells[c_idx]
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                _set_cell_borders(cell, color=theme["border"], sz="4")
                _set_cell_margins(cell, top=90, bottom=90, left=110, right=110)
                _set_cell_shading(cell, theme["table_head_bg"])
                cp = cell.paragraphs[0]
                al = aligns[c_idx] if c_idx < len(aligns) else "start"
                _set_bidi_para(cp, al)
                cp.paragraph_format.space_after = Pt(0)
                cp.paragraph_format.line_spacing = 1.25
                inlines = headers[c_idx] if c_idx < len(headers) else []
                _emit_inlines_docx(cp, inlines, cs_font, latin_font, code_font, body_size - 0.5, theme, base_color=theme["heading"], force_bold=True)

            # Data rows
            for r_idx, row_cells in enumerate(rows):
                drow = tbl.rows[r_idx + 1]
                drow._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
                for c_idx in range(ncols):
                    cell = drow.cells[c_idx]
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                    _set_cell_borders(cell, color=theme["border"], sz="4")
                    _set_cell_margins(cell, top=80, bottom=80, left=110, right=110)
                    if r_idx % 2 == 1:
                        _set_cell_shading(cell, theme["table_alt_bg"])
                    cp = cell.paragraphs[0]
                    al = aligns[c_idx] if c_idx < len(aligns) else "start"
                    _set_bidi_para(cp, al)
                    cp.paragraph_format.space_after = Pt(0)
                    cp.paragraph_format.line_spacing = 1.25
                    inlines = row_cells[c_idx] if c_idx < len(row_cells) else []
                    _emit_inlines_docx(cp, inlines, cs_font, latin_font, code_font, body_size - 0.5, theme)

            sp = doc.add_paragraph()
            _set_bidi_para(sp, "start")
            sp.paragraph_format.space_after = Pt(4)

        elif b.kind == "image":
            img_path = Path(b.data["src"])
            if not img_path.is_absolute():
                img_path = (base_dir / img_path).resolve()
            if img_path.exists():
                ip = doc.add_paragraph()
                _set_bidi_para(ip, "center")
                ip.paragraph_format.space_before = Pt(6)
                ip.paragraph_format.space_after = Pt(3 if b.data["alt"] else 8)
                ip.add_run().add_picture(str(img_path), width=Inches(5.8))
                if b.data["alt"]:
                    cp = doc.add_paragraph()
                    _set_bidi_para(cp, "center")
                    cp.paragraph_format.space_after = Pt(8)
                    _add_styled_run(cp, b.data["alt"], cs_font, latin_font, max(9.5, body_size - 2.0), color_hex=theme["muted"], rtl=True)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))

    # Sanitize Mac artifacts & ensure <w:bidi/> is first child of every <w:sectPr>
    items = vd.read_parts(str(out_path))
    vd.force_section_bidi(items)
    vd.sanitize_package(items)
    vd.write_parts(str(out_path), items)


# ---------------------------------------------------------------------------
# PDF Builders: Word COM (100% DOCX parity + vector fonts) & Edge Headless
# ---------------------------------------------------------------------------

def export_pdf_via_word(docx_path: Path, pdf_path: Path) -> None:
    """Convert .docx to .pdf via isolated Microsoft Word COM instance."""
    import win32com.client  # type: ignore

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc = word.Documents.Open(str(docx_path.resolve()), ReadOnly=True)
        doc.Fields.Update()
        doc.ExportAsFixedFormat(str(pdf_path.resolve()), 17)
        doc.Close(False)
    finally:
        word.Quit(False)


def _inlines_to_html(inlines: List[InlineNode]) -> str:
    parts: List[str] = []
    for node in inlines:
        if node.kind == "code":
            parts.append(f'<code dir="ltr">{html_lib.escape(node.text)}</code>')
            continue
        inner_parts: List[str] = []
        for kind, seg in split_bidi_runs(node.text):
            esc = html_lib.escape(seg)
            if kind == "ltr":
                inner_parts.append(f'<span dir="ltr" class="ltr">{esc}</span>')
            elif kind == "ltr_num":
                inner_parts.append(f'<span dir="ltr" class="ltr-num">{esc}</span>')
            else:
                inner_parts.append(esc)
        html_txt = "".join(inner_parts)
        if node.strike:
            html_txt = f"<del>{html_txt}</del>"
        if node.italic:
            html_txt = f"<em>{html_txt}</em>"
        if node.bold:
            html_txt = f"<strong>{html_txt}</strong>"
        if node.kind == "link":
            href = html_lib.escape(node.url, quote=True)
            html_txt = f'<a href="{href}">{html_txt}</a>'
        parts.append(html_txt)
    return "".join(parts)


def build_html_for_pdf(blocks: List[Block], meta: Dict[str, Any], base_dir: Path) -> str:
    cs_font = str(meta["font"])
    heading_font = str(meta["heading_font"])
    latin_font = str(meta["latin_font"])
    code_font = str(meta["code_font"])
    body_size = float(meta["size"])
    justify = bool(meta["justify"])
    theme = THEMES.get(str(meta["theme"]).lower(), THEMES["neutral"])

    font_faces = []
    for fname in {cs_font, heading_font}:
        ttf = find_font_file(fname)
        if ttf is not None:
            url = ttf.resolve().as_uri()
            font_faces.append(
                f'@font-face {{ font-family: "{fname}"; src: url("{url}") format("truetype"); font-weight: normal; font-style: normal; }}'
            )

    header_text = str(meta.get("header", "")).strip()
    footer_text = str(meta.get("footer", "")).strip()
    page_numbers = bool(meta.get("page_numbers", True))

    top_css = (
        f'@top-right {{ content: "{html_lib.escape(header_text)}"; font-family: "{cs_font}", "{latin_font}", sans-serif; font-size: 9.5pt; color: #{theme["muted"]}; }}'
        if header_text else ""
    )
    if page_numbers and footer_text:
        bot_content = f'"{html_lib.escape(footer_text)}  ·  صفحه " counter(page, persian) " از " counter(pages, persian)'
    elif page_numbers:
        bot_content = '"صفحه " counter(page, persian) " از " counter(pages, persian)'
    elif footer_text:
        bot_content = f'"{html_lib.escape(footer_text)}"'
    else:
        bot_content = ""
    bot_css = (
        f'@bottom-center {{ content: {bot_content}; font-family: "{cs_font}", "{latin_font}", sans-serif; font-size: 9.5pt; color: #{theme["muted"]}; direction: rtl; }}'
        if bot_content else ""
    )

    body_html: List[str] = []
    title = str(meta.get("title", "")).strip()
    subtitle = str(meta.get("subtitle", "")).strip()
    author = str(meta.get("author", "")).strip()
    date_str = str(meta.get("date", "")).strip()

    if title:
        cls = "doc-cover" if meta.get("title_page") else "doc-header"
        body_html.append(f'<header class="{cls}">')
        body_html.append(f'<h1 class="doc-title">{_inlines_to_html([InlineNode("text", title, bold=True)])}</h1>')
        if subtitle:
            body_html.append(f'<p class="doc-subtitle">{_inlines_to_html([InlineNode("text", subtitle)])}</p>')
        mparts = [x for x in (author, date_str) if x]
        if mparts:
            body_html.append(f'<p class="doc-meta">{_inlines_to_html([InlineNode("text", "  ·  ".join(mparts))])}</p>')
        body_html.append("</header>")

    if meta.get("toc"):
        headings = [b for b in blocks if b.kind == "heading" and b.data["level"] <= 3]
        if headings:
            body_html.append('<nav class="toc"><h2>فهرست مطالب</h2><ul>')
            for hb in headings:
                lvl = hb.data["level"]
                body_html.append(f'<li class="toc-l{lvl}">{_inlines_to_html(hb.data["inlines"])}</li>')
            body_html.append("</ul></nav>")

    for b in blocks:
        if b.kind == "pagebreak":
            body_html.append('<div class="pagebreak"></div>')
        elif b.kind == "hr":
            body_html.append("<hr>")
        elif b.kind == "heading":
            lvl = b.data["level"]
            body_html.append(f"<h{lvl}>{_inlines_to_html(b.data['inlines'])}</h{lvl}>")
        elif b.kind == "paragraph":
            body_html.append(f"<p>{_inlines_to_html(b.data['inlines'])}</p>")
        elif b.kind == "list":
            # Group contiguous items cleanly via flat indented UL/OL CSS for exact nesting
            body_html.append('<div class="md-list">')
            for item in b.data["items"]:
                mark_r = item["level"] * 1.4
                pad = 1.2 + mark_r
                if item["ordered"]:
                    num_fa = str(item["num"]).translate(_EN_TO_FA_TRANS)
                    mark = f'<span class="li-mark" style="right:{mark_r}em;">{num_fa}.</span>'
                else:
                    mark = f'<span class="li-mark" style="right:{mark_r}em;">•</span>'
                body_html.append(f'<div class="li-row" style="padding-right:{pad}em;">{mark}<div class="li-body">{_inlines_to_html(item["inlines"])}</div></div>')
            body_html.append("</div>")
        elif b.kind == "blockquote":
            callout = b.data.get("callout")
            labels = {"NOTE": "نکته", "TIP": "پیشنهاد", "IMPORTANT": "مهم", "WARNING": "هشدار", "CAUTION": "احتیاط"}
            inner = []
            if callout:
                inner.append(f'<p class="callout-title">{labels.get(callout, callout)}:</p>')
            for qp in b.data["paras"]:
                inner.append(f"<p>{_inlines_to_html(qp)}</p>")
            body_html.append(f'<blockquote class="callout">{"".join(inner)}</blockquote>')
        elif b.kind == "code_block":
            body_html.append(f'<pre dir="ltr"><code>{html_lib.escape(b.data["code"])}</code></pre>')
        elif b.kind == "table":
            ths = "".join(
                f'<th style="text-align:{("center" if a=="center" else ("left" if a=="end" else "right"))};">{_inlines_to_html(h)}</th>'
                for h, a in zip(b.data["headers"], b.data["aligns"])
            )
            trs = []
            for r in b.data["rows"]:
                tds = "".join(
                    f'<td style="text-align:{("center" if (idx < len(b.data["aligns"]) and b.data["aligns"][idx]=="center") else ("left" if (idx < len(b.data["aligns"]) and b.data["aligns"][idx]=="end") else "right"))};">{_inlines_to_html(c)}</td>'
                    for idx, c in enumerate(r)
                )
                trs.append(f"<tr>{tds}</tr>")
            body_html.append(f'<table><thead><tr>{ths}</tr></thead><tbody>{"".join(trs)}</tbody></table>')
        elif b.kind == "image":
            img_path = Path(b.data["src"])
            if not img_path.is_absolute():
                img_path = (base_dir / img_path).resolve()
            if img_path.exists():
                cap = f"<figcaption>{html_lib.escape(b.data['alt'])}</figcaption>" if b.data["alt"] else ""
                body_html.append(f'<figure><img src="{img_path.as_uri()}" alt="{html_lib.escape(b.data["alt"])}">{cap}</figure>')

    text_align = "justify" if justify else "right"
    return f"""<!DOCTYPE html>
<html lang="fa" dir="rtl">
<head>
<meta charset="utf-8">
<style>
{chr(10).join(font_faces)}
@page {{
  size: A4;
  margin: 20mm 20mm 20mm 20mm;
  {top_css}
  {bot_css}
}}
@page :first {{
  {"@top-right { content: none; } @bottom-center { content: none; }" if meta.get("title_page") else ""}
}}
body {{
  font-family: "{cs_font}", "{latin_font}", Tahoma, serif;
  font-size: {body_size}pt;
  line-height: 1.7;
  color: #111111;
  direction: rtl;
  text-align: {text_align};
  margin: 0;
}}
.doc-header {{
  border-bottom: 1.5pt solid #{theme["border"]};
  padding-bottom: 10pt;
  margin-bottom: 14pt;
}}
.doc-cover {{
  text-align: center;
  padding-top: 120pt;
  page-break-after: always;
}}
.doc-title {{
  font-family: "{heading_font}", "{latin_font}", serif;
  font-size: {body_size + 7}pt;
  color: #{theme["heading"]};
  margin: 0 0 4pt 0;
}}
.doc-subtitle {{ color: #{theme["muted"]}; font-size: {body_size + 1}pt; margin: 0 0 4pt 0; }}
.doc-meta {{ color: #{theme["muted"]}; font-size: {max(10.0, body_size - 1.5)}pt; margin: 0; }}
h1, h2, h3, h4, h5, h6 {{
  font-family: "{heading_font}", "{latin_font}", serif;
  color: #{theme["heading"]};
  break-after: avoid;
  break-inside: avoid;
  line-height: 1.4;
  text-align: right;
}}
h1 {{ font-size: {body_size + 4.5}pt; margin: 16pt 0 6pt; }}
h2 {{ font-size: {body_size + 2.5}pt; margin: 13pt 0 5pt; }}
h3 {{ font-size: {body_size + 1}pt; margin: 10pt 0 4pt; }}
p {{ margin: 0 0 7pt 0; }}
.ltr {{ direction: ltr; unicode-bidi: isolate; font-family: "{latin_font}", serif; font-size: {max(9.5, body_size - 1.5 if "nazanin" in cs_font.lower() else body_size)}pt; }}
.ltr-num {{ direction: ltr; unicode-bidi: isolate; }}
code {{
  font-family: "{code_font}", monospace;
  font-size: {max(9.0, body_size - 2.5)}pt;
  direction: ltr;
  unicode-bidi: isolate;
  background: #{theme["code_bg"]};
  padding: 1pt 4pt;
  border-radius: 3pt;
}}
pre {{
  direction: ltr;
  text-align: left;
  background: #{theme["code_bg"]};
  border: 0.75pt solid #{theme["border"]};
  border-radius: 4pt;
  padding: 8pt 10pt;
  margin: 8pt 0;
  white-space: pre-wrap;
  break-inside: avoid;
}}
pre code {{ background: none; padding: 0; font-size: 9.5pt; line-height: 1.4; }}
blockquote.callout {{
  margin: 8pt 0;
  padding: 8pt 12pt;
  border-right: 3pt solid #{theme["accent"]};
  background: #{theme["callout_bg"]};
  break-inside: avoid;
}}
.callout-title {{ font-weight: bold; color: #{theme["accent"]}; margin-bottom: 3pt; }}
.md-list {{ margin: 4pt 0 8pt 0; }}
.li-row {{ position: relative; margin-bottom: 3pt; }}
.li-mark {{ position: absolute; right: 0; font-weight: bold; }}
.li-body {{ display: block; }}
table {{
  width: 100%;
  border-collapse: collapse;
  margin: 8pt 0 10pt 0;
  font-size: {body_size - 0.5}pt;
  direction: rtl;
}}
thead {{ display: table-header-group; }}
tr {{ break-inside: avoid; }}
th, td {{ border: 0.75pt solid #{theme["border"]}; padding: 5pt 8pt; vertical-align: middle; }}
th {{ background: #{theme["table_head_bg"]}; color: #{theme["heading"]}; font-weight: bold; }}
tbody tr:nth-child(even) {{ background: #{theme["table_alt_bg"]}; }}
.toc {{ background: #{theme["callout_bg"]}; border: 0.75pt solid #{theme["border"]}; padding: 10pt 14pt; margin-bottom: 12pt; break-inside: avoid; }}
.toc h2 {{ margin-top: 0; font-size: {body_size + 1.5}pt; }}
.toc ul {{ list-style: none; margin: 0; padding: 0; }}
.toc-l2 {{ padding-right: 1.2em; }}
.toc-l3 {{ padding-right: 2.4em; }}
hr {{ border: none; border-top: 0.75pt solid #{theme["border"]}; margin: 10pt 0; }}
figure {{ text-align: center; margin: 10pt 0; break-inside: avoid; }}
figure img {{ max-width: 90%; height: auto; }}
figcaption {{ color: #{theme["muted"]}; font-size: {max(9.5, body_size - 2)}pt; margin-top: 4pt; }}
.pagebreak {{ page-break-after: always; }}
</style>
</head>
<body>
{"".join(body_html)}
</body>
</html>"""


def export_pdf_via_edge(blocks: List[Block], meta: Dict[str, Any], pdf_path: Path, base_dir: Path) -> None:
    edge_candidates = [
        shutil.which("msedge"),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        shutil.which("chrome"),
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    ]
    browser = next((c for c in edge_candidates if c and Path(c).exists()), None)
    if not browser:
        raise RuntimeError("Neither Microsoft Edge nor Chrome was found for HTML->PDF export.")

    html_str = build_html_for_pdf(blocks, meta, base_dir)
    with tempfile.TemporaryDirectory() as td:
        hp = Path(td) / "doc.html"
        hp.write_text(html_str, encoding="utf-8")
        pdf_path.parent.mkdir(parents=True, exist_ok=True)
        res = subprocess.run(
            [
                browser,
                "--headless",
                "--disable-gpu",
                "--no-pdf-header-footer",
                f"--print-to-pdf={pdf_path.resolve()}",
                hp.resolve().as_uri(),
            ],
            capture_output=True,
            text=True,
            timeout=60,
        )
        if res.returncode != 0 or not pdf_path.exists():
            raise RuntimeError(f"Browser PDF export failed: {res.stderr or res.stdout}")


# ---------------------------------------------------------------------------
# Verification Helpers
# ---------------------------------------------------------------------------

def verify_generated_docx(docx_path: Path, expected_fonts: Sequence[str]) -> int:
    errs, warns = vd.check_integrity(str(docx_path))
    e2, w2, notes = vd.check(str(docx_path), [f for f in expected_fonts if f])
    errs.extend(e2)
    warns.extend(w2)
    for n in notes:
        print(f"DOCX INFO: {n}")
    for w in warns:
        print(f"DOCX WARN: {w}")
    for e in errs:
        print(f"DOCX ERR : {e}")
    return 1 if errs else 0


def verify_generated_pdf(pdf_path: Path, expected_fonts: Sequence[str]) -> int:
    pages = vp.extract_pages(str(pdf_path))
    full = "\n".join(pages)
    errs, warns = [], []
    print(f"PDF INFO: pages={len(pages)}")
    for i, page in enumerate(pages, 1):
        lines = [l.strip() for l in page.split("\n") if l.strip()]
        content = [l for l in lines if not re.fullmatch(r"[\d۰-۹]+|صفحه\s*[\d۰-۹]+\s*از\s*[\d۰-۹]+", l)]
        if len(content) < 2 and i < len(pages):
            warns.append(f"page {i}: near-empty ({len(content)} lines)")
    ar = re.findall(r"[يكة٠-٩]", full)
    if ar:
        errs.append(f"Arabic chars found in PDF text: {set(ar)}")
    ferr, fwarn = vp.font_report(str(pdf_path), [f.replace(" ", "") for f in expected_fonts] + list(expected_fonts))
    errs.extend(ferr)
    warns.extend(fwarn)
    for w in warns:
        print(f"PDF WARN: {w}")
    for e in errs:
        print(f"PDF ERR : {e}")
    return 1 if errs else 0


# ---------------------------------------------------------------------------
# Main CLI
# ---------------------------------------------------------------------------

def main(argv: Optional[Sequence[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="Convert Persian Markdown to RTL DOCX/PDF.")
    ap.add_argument("input", help="Input Markdown (.md) file")
    ap.add_argument("-o", "--output", help="Output file path (.docx, .pdf, or stem)")
    ap.add_argument("--format", choices=["auto", "docx", "pdf", "both"], default="auto")
    ap.add_argument("--font", help="Default Persian font (default: B Nazanin)")
    ap.add_argument("--heading-font", help="Heading font (default: same as --font)")
    ap.add_argument("--latin-font", help="Latin font (default: Times New Roman)")
    ap.add_argument("--code-font", help="Code font (default: Consolas)")
    ap.add_argument("--size", type=float, help="Body font size in pt")
    ap.add_argument("--justify", action="store_true", help="Justify Persian paragraphs")
    ap.add_argument("--toc", action="store_true", help="Include Table of Contents")
    ap.add_argument("--title-page", action="store_true", help="Put title on dedicated cover page")
    ap.add_argument("--theme", choices=["neutral", "navy", "emerald"], help="Color theme")
    ap.add_argument("--pdf-engine", choices=["auto", "word", "edge"], default="auto")
    ap.add_argument("--no-cleanup", action="store_true", help="Skip persian_cleanup pass")
    ap.add_argument("--no-verify", action="store_true", help="Skip post-generation checks")
    ap.add_argument("--preview-png", action="store_true", help="Render PDF pages to PNG alongside output")
    args = ap.parse_args(argv)

    in_path = Path(args.input).resolve()
    if not in_path.exists():
        print(f"Input file not found: {in_path}", file=sys.stderr)
        return 1

    raw_md = in_path.read_text(encoding="utf-8")
    fm, body = parse_frontmatter(raw_md)

    default_font = args.font or fm.get("font") or "B Nazanin"
    is_vazir = "vazir" in default_font.lower()
    meta: Dict[str, Any] = {
        "title": fm.get("title", ""),
        "subtitle": fm.get("subtitle", ""),
        "author": fm.get("author", ""),
        "date": fm.get("date", ""),
        "font": default_font,
        "heading_font": args.heading_font or fm.get("heading_font") or default_font,
        "latin_font": args.latin_font or fm.get("latin_font") or ("Vazirmatn" if is_vazir else "Times New Roman"),
        "code_font": args.code_font or fm.get("code_font") or "Consolas",
        "size": float(args.size or fm.get("size") or (11 if is_vazir else 13)),
        "line_spacing": float(fm.get("line_spacing", 1.35)),
        "justify": bool(args.justify or fm.get("justify", False)),
        "header": fm.get("header", ""),
        "footer": fm.get("footer", ""),
        "page_numbers": bool(fm.get("page_numbers", True)),
        "title_page": bool(args.title_page or fm.get("title_page", False)),
        "toc": bool(args.toc or fm.get("toc", False)),
        "theme": args.theme or fm.get("theme") or "neutral",
        "cleanup": False if args.no_cleanup else bool(fm.get("cleanup", True)),
        "digits": str(fm.get("digits", "fa")).lower(),
        "pdf_engine": args.pdf_engine if args.pdf_engine != "auto" else str(fm.get("pdf_engine", "auto")).lower(),
    }

    # Resolve output format and paths
    fmt = args.format
    if args.output:
        out_arg = Path(args.output)
        ext = out_arg.suffix.lower()
        if fmt == "auto":
            fmt = "pdf" if ext == ".pdf" else "docx"
        stem = out_arg.with_suffix("") if ext in (".docx", ".pdf") else out_arg
    else:
        if fmt == "auto":
            fmt = "docx"
        stem = in_path.with_suffix("")

    want_docx = fmt in ("docx", "both")
    want_pdf = fmt in ("pdf", "both")
    docx_path = stem.with_suffix(".docx")
    pdf_path = stem.with_suffix(".pdf")

    caps = inspect_font_capabilities(str(meta["font"]))
    blocks = parse_markdown(body, meta["cleanup"], meta["digits"] != "en", caps)

    expected_fonts = [str(meta["font"]), str(meta["heading_font"]), str(meta["latin_font"]), str(meta["code_font"])]
    rc = 0

    # Determine PDF strategy
    pdf_engine = meta["pdf_engine"]
    if pdf_engine == "auto":
        try:
            import win32com.client  # noqa: F401
            pdf_engine = "word"
        except Exception:
            pdf_engine = "edge"

    temp_docx: Optional[Path] = None
    build_docx_path = docx_path if want_docx else None
    if want_pdf and not want_docx and pdf_engine == "word":
        temp_docx = Path(tempfile.mkdtemp()) / "temp_build.docx"
        build_docx_path = temp_docx

    if build_docx_path is not None:
        build_docx(blocks, meta, build_docx_path, in_path.parent, caps)
        if want_docx:
            print(f"Wrote DOCX: {docx_path}")
            if not args.no_verify:
                rc |= verify_generated_docx(docx_path, expected_fonts)

    if want_pdf:
        if pdf_engine == "word" and build_docx_path is not None:
            try:
                export_pdf_via_word(build_docx_path, pdf_path)
            except Exception as exc:
                print(f"Word COM export failed ({exc}); falling back to Edge headless.")
                export_pdf_via_edge(blocks, meta, pdf_path, in_path.parent)
        else:
            export_pdf_via_edge(blocks, meta, pdf_path, in_path.parent)
        print(f"Wrote PDF : {pdf_path}")
        if not args.no_verify:
            rc |= verify_generated_pdf(pdf_path, expected_fonts)
        if args.preview_png and pdf_path.exists():
            doc_pdf = pymupdf.open(str(pdf_path))
            for idx, page in enumerate(doc_pdf, 1):
                png_out = pdf_path.with_name(f"{pdf_path.stem}_page{idx}.png")
                page.get_pixmap(dpi=150).save(str(png_out))
                print(f"Preview   : {png_out}")

    if temp_docx is not None and temp_docx.parent.exists():
        shutil.rmtree(temp_docx.parent, ignore_errors=True)

    return rc


if __name__ == "__main__":
    raise SystemExit(main())
