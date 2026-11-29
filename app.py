"""
التطبيق الرئيسي الكامل لمنصة الخدمات التعليمية والأنشطة المدرسية والاستوديو الاحترافي
===================================================================================
- يخدم الواجهة الرئيسية (index.html) وجميع الأدوات والملفات التعليمية التفاعلية.
- يحتوي على محرك محلي فائق السرعة (Pure-Python OOXML) لتحويل HTML إلى Excel (.xlsx)
  و Word (.docx) و PowerPoint (.pptx) محلياً بدون أي اعتماديات ثقيلة أو خدمات خارجية.
- متوافق مع النشر على Render (gunicorn app:app) والتشغيل المحلي المباشر (python3 app.py).
"""

from __future__ import annotations

import base64
import html as html_lib
import io
import json
import mimetypes
import os
import re
import time
import urllib.parse
import urllib.request
import zipfile
from dataclasses import dataclass, field
from html.parser import HTMLParser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as xml_escape

try:
    from flask import Flask, Response, jsonify, request, send_file, send_from_directory

    HAS_FLASK = True
except ImportError:
    HAS_FLASK = False

BASE_DIR = Path(__file__).resolve().parent
PUBLIC_DIR = BASE_DIR / "public"
EDU_TEMPLATES_DIR = PUBLIC_DIR / "edu_templates"
EXAM_EDITOR_DIR = PUBLIC_DIR / "anwer-exam-editor"
DATA_DIR = BASE_DIR / "data"
OUTPUTS_DIR = DATA_DIR / "outputs"
PROCESSED_CANVA_DIR = DATA_DIR / "edu_canva_processed"
CANVA_IMG_CACHE_DIR = DATA_DIR / "canva_img_cache"
FETCHED_CANVA_FILE = DATA_DIR / "edu_canva_fetched.json"
STUDIO_CANVA_CUSTOM_FILE = DATA_DIR / "studio_canva_custom.json"
GOOGLE_ACCOUNTS_FILE = DATA_DIR / "canva_google_accounts.json"

for d in (DATA_DIR, OUTPUTS_DIR, PROCESSED_CANVA_DIR, CANVA_IMG_CACHE_DIR):
    d.mkdir(parents=True, exist_ok=True)


# ==============================================================================
# 1. قوالب كانفا والسمات المدمجة (Educational Services + Presentation Studio)
# ==============================================================================

EDU_CANVA_TEMPLATES: List[Dict[str, Any]] = [
    {
        "id": "canva_tpl_EAF-1kLSdBs",
        "canva_id": "EAF-1kLSdBs",
        "name": "قالب كانفا — تقرير الأداء والإنجاز السنوي A4",
        "category": "تقارير مدرسية",
        "source": "Canva Marketplace",
        "layout": "royal_double",
        "font_family": "Cairo",
        "heading_font": "Amiri",
        "description": "قالب كانفا A4 رسمي بالزيتي والذهبي المعتمد لتقارير الإنجاز والملفات السنوية.",
        "colors": {
            "primary": "#2f5d50",
            "secondary": "#1d3b32",
            "accent": "#d4a448",
            "bg": "#fafaf7",
            "card_bg": "#ffffff",
            "text_dark": "#13221d",
            "text_light": "#ffffff",
        },
        "badge_text": "Canva A4 رسمي",
    },
    {
        "id": "canva_tpl_EAG-d21lfTM",
        "canva_id": "EAG-d21lfTM",
        "name": "قالب كانفا — الأزرق الهندسي لتقارير البرامج والأنشطة",
        "category": "ملفات تعليمية",
        "source": "Canva Marketplace",
        "layout": "geometric_split",
        "font_family": "Cairo",
        "heading_font": "Cairo",
        "description": "تصميم كانفا احترافي بالأزرق الملكي والسماوي لبطاقات الأنشطة والشواهد.",
        "colors": {
            "primary": "#1e3a8a",
            "secondary": "#0f2942",
            "accent": "#0284c7",
            "bg": "#f8fafc",
            "card_bg": "#ffffff",
            "text_dark": "#0f172a",
            "text_light": "#ffffff",
        },
        "badge_text": "الأكثر استخداماً",
    },
    {
        "id": "canva_tpl_EAG0x9mK2LP",
        "canva_id": "EAG0x9mK2LP",
        "name": "قالب كانفا — وردي وذهبي للأنشطة الطلابية النسائية",
        "category": "أنشطة طلابية",
        "source": "Canva Marketplace",
        "layout": "pastel_card",
        "font_family": "Cairo",
        "heading_font": "Amiri",
        "description": "قالب أنيق مناسب لملفات المعلمات والأنشطة الطلابية وبطاقات التوثيق.",
        "colors": {
            "primary": "#9d174d",
            "secondary": "#701a75",
            "accent": "#f59e0b",
            "bg": "#fdf2f8",
            "card_bg": "#ffffff",
            "text_dark": "#3b0764",
            "text_light": "#ffffff",
        },
        "badge_text": "أنشطة وفعاليات",
    },
    {
        "id": "canva_exec_navy",
        "canva_id": "exec-navy",
        "name": "كحلي تنفيذي فاخر",
        "category": "عروض رسمية",
        "source": "Canva Studio",
        "layout": "modern_card",
        "font_name": "Cairo",
        "description": "تصميم تنفيذي حديث بألوان الكحلي والذهبي.",
        "colors": {
            "primary": "#0F2942",
            "secondary": "#1D4E89",
            "accent": "#F59E0B",
            "bg": "#F8FAFC",
            "card_bg": "#FFFFFF",
            "text_dark": "#0F172A",
            "text_light": "#FFFFFF",
        },
        "badge_text": "تنفيذي",
    },
]

ARABIC_DIGITS_MAP = str.maketrans("٠١٢٣٤٥٦٧٨٩٫٬", "0123456789.,")


def clean_text(val: str) -> str:
    return re.sub(r"\s+", " ", html_lib.unescape(val or "")).strip()


def sanitize_filename(prefix: str, ext: str) -> str:
    cleaned = re.sub(r"[^a-zA-Z0-9\u0600-\u06FF_-]+", "_", prefix or "document").strip("_")[:48]
    return f"{cleaned or 'document'}_{int(time.time() * 1000)}.{ext}"


def normalize_hex(raw: str, fallback: str = "") -> str:
    if not raw:
        return fallback
    m = re.search(r"#([0-9a-fA-F]{3,6})\b", raw)
    if m:
        h = m.group(1).upper()
        if len(h) == 3:
            h = "".join(ch * 2 for ch in h)
        return h if len(h) == 6 else fallback
    rgb = re.search(r"rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)", raw, re.I)
    if rgb:
        return "".join(f"{max(0, min(255, int(rgb.group(i)))):02X}" for i in (1, 2, 3))
    return fallback


def is_light_hex(hex6: str) -> bool:
    if len(hex6) != 6:
        return True
    r, g, b = int(hex6[0:2], 16), int(hex6[2:4], 16), int(hex6[4:6], 16)
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255.0 > 0.62


def parse_number(text: str) -> Optional[float]:
    t = clean_text(text).translate(ARABIC_DIGITS_MAP).replace(",", "").replace(" ", "")
    if not t or len(t) > 14 or re.match(r"^0\d+$", t):
        return None
    if re.match(r"^[+-]?\d+(?:\.\d+)?$", t):
        try:
            return float(t)
        except ValueError:
            return None
    return None


def col_letter(idx: int) -> str:
    n = idx + 1
    out = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


# ==============================================================================
# 2. محلل HTML المحلي السريع واستخلاص الجداول والعناصر والألوان والصور
# ==============================================================================


@dataclass
class HtmlBlock:
    kind: str  # banner, card, heading, paragraph, bullet, table, image
    text: str = ""
    subtext: str = ""
    level: int = 2
    bg_hex: str = ""
    fg_hex: str = ""
    border_hex: str = ""
    rows: List[List[Tuple[str, bool, int, int]]] = field(default_factory=list)
    table_caption: str = ""
    image_data: str = ""


class FastHtmlDomExtractor(HTMLParser):
    """محلل HTML سريع جداً مبني على المكتبة القياسية لاستخلاص الجداول والنصوص والألوان والصور بدقة."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.in_ignore_depth = 0
        self.in_style = False
        self.css_chunks: List[str] = []
        self.in_title = False
        self.doc_title_parts: List[str] = []

        self.blocks: List[HtmlBlock] = []
        self.tables: List[Dict[str, Any]] = []
        self.links: List[Dict[str, str]] = []

        self.active_text_tag: Optional[str] = None
        self.active_text_buf: List[str] = []
        self.active_text_attrs: Dict[str, str] = {}
        self.last_heading: str = ""

        # Table parsing state
        self.table_depth = 0
        self.cur_rows: List[List[Tuple[str, bool, int, int]]] = []
        self.cur_row: List[Tuple[str, bool, int, int]] = []
        self.cur_caption_buf: List[str] = []
        self.in_caption = False
        self.in_cell = False
        self.cell_is_header = False
        self.cell_colspan = 1
        self.cell_rowspan = 1
        self.cell_buf: List[str] = []
        self.in_thead = False

        # Banner/Card state
        self.box_depth = 0
        self.cur_box_kind = ""
        self.cur_box_attrs: Dict[str, str] = {}
        self.cur_box_buf: List[str] = []

    def handle_starttag(self, tag: str, attrs_list: List[Tuple[str, Optional[str]]]) -> None:
        tag = tag.lower()
        attrs = {k.lower(): (v or "") for k, v in attrs_list}
        classes = set(attrs.get("class", "").split())

        if tag == "style":
            self.in_style = True
            return
        if tag in ("script", "noscript", "template"):
            self.in_ignore_depth += 1
            return
        if self.in_ignore_depth > 0:
            return

        if tag == "title":
            self.in_title = True
            return

        if tag == "a" and attrs.get("href"):
            href = attrs["href"].strip()
            if href and not href.startswith("#") and not href.startswith("javascript:"):
                self.links.append({"url": href, "title": attrs.get("title", ""), "anchor_text": ""})

        if tag == "img":
            src = attrs.get("src", "").strip()
            if src.startswith("data:image/") and len(src) > 120:
                self.blocks.append(HtmlBlock(kind="image", image_data=src))
            return

        if tag == "table":
            self.table_depth += 1
            if self.table_depth == 1:
                self.cur_rows = []
                self.cur_caption_buf = []
            return

        if self.table_depth == 1:
            if tag == "thead":
                self.in_thead = True
            elif tag == "caption":
                self.in_caption = True
            elif tag == "tr":
                self.cur_row = []
            elif tag in ("th", "td"):
                self.in_cell = True
                self.cell_is_header = (tag == "th") or self.in_thead
                try:
                    self.cell_colspan = max(1, int(attrs.get("colspan", "1") or "1"))
                except ValueError:
                    self.cell_colspan = 1
                try:
                    self.cell_rowspan = max(1, int(attrs.get("rowspan", "1") or "1"))
                except ValueError:
                    self.cell_rowspan = 1
                self.cell_buf = []
            return

        if classes & {"header-banner", "cover"} or ("slide" in classes and "cover" in classes):
            if self.box_depth == 0:
                self.box_depth = 1
                self.cur_box_kind = "banner"
                self.cur_box_attrs = attrs
                self.cur_box_buf = []
                return
        if classes & {"highlight-box", "card", "kpi"} or tag == "blockquote":
            if self.box_depth == 0:
                self.box_depth = 1
                self.cur_box_kind = "card"
                self.cur_box_attrs = attrs
                self.cur_box_buf = []
                return
        if self.box_depth > 0:
            self.box_depth += 1
            return

        if tag in ("h1", "h2", "h3", "h4", "p", "li") and not self.active_text_tag:
            self.active_text_tag = tag
            self.active_text_attrs = attrs
            self.active_text_buf = []

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag == "style":
            self.in_style = False
            return
        if tag in ("script", "noscript", "template"):
            if self.in_ignore_depth > 0:
                self.in_ignore_depth -= 1
            return
        if self.in_ignore_depth > 0:
            return
        if tag == "title":
            self.in_title = False
            return

        if self.table_depth == 1:
            if tag == "thead":
                self.in_thead = False
            elif tag == "caption":
                self.in_caption = False
            elif tag in ("th", "td") and self.in_cell:
                txt = clean_text("".join(self.cell_buf))
                self.cur_row.append((txt, self.cell_is_header, self.cell_colspan, self.cell_rowspan))
                self.in_cell = False
            elif tag == "tr":
                if self.cur_row:
                    self.cur_rows.append(self.cur_row)
                    self.cur_row = []
            elif tag == "table":
                self.table_depth = 0
                if self.cur_rows:
                    cap = clean_text("".join(self.cur_caption_buf)) or self.last_heading
                    self.tables.append({"caption": cap, "rows": self.cur_rows})
                    self.blocks.append(HtmlBlock(kind="table", rows=self.cur_rows, table_caption=cap))
                self.cur_rows = []
            return
        elif tag == "table" and self.table_depth > 1:
            self.table_depth -= 1
            return

        if self.box_depth > 0:
            self.box_depth -= 1
            if self.box_depth == 0:
                txt = clean_text("".join(self.cur_box_buf))
                if txt:
                    st = self.cur_box_attrs.get("style", "")
                    bg = normalize_hex((re.search(r"background(?:-color)?\s*:\s*([^;]+)", st, re.I) or [None, ""])[1], "")
                    fg = normalize_hex((re.search(r"(?:^|;)\s*color\s*:\s*([^;]+)", st, re.I) or [None, ""])[1], "")
                    br = normalize_hex((re.search(r"border[^;]*?(#[0-9a-fA-F]{3,6})", st, re.I) or [None, ""])[1], "")
                    self.blocks.append(HtmlBlock(kind=self.cur_box_kind, text=txt, bg_hex=bg, fg_hex=fg, border_hex=br))
            else:
                self.cur_box_buf.append(" ")
            return

        if tag == self.active_text_tag:
            txt = clean_text("".join(self.active_text_buf))
            if txt:
                if tag in ("h1", "h2", "h3", "h4"):
                    self.last_heading = txt
                    self.blocks.append(HtmlBlock(kind="heading", text=txt, level=int(tag[1])))
                elif tag == "li":
                    self.blocks.append(HtmlBlock(kind="bullet", text=txt))
                else:
                    self.blocks.append(HtmlBlock(kind="paragraph", text=txt))
            self.active_text_tag = None
            self.active_text_buf = []

    def handle_data(self, data: str) -> None:
        if self.in_style:
            self.css_chunks.append(data)
            return
        if self.in_ignore_depth > 0:
            return
        if self.in_title:
            self.doc_title_parts.append(data)
            return
        if self.table_depth == 1:
            if self.in_caption:
                self.cur_caption_buf.append(data)
            elif self.in_cell:
                self.cell_buf.append(data)
            return
        if self.box_depth > 0:
            self.cur_box_buf.append(data)
            return
        if self.active_text_tag:
            self.active_text_buf.append(data)


def extract_css_palette(css_text: str) -> Dict[str, str]:
    def find_col(sel_pat: str, prop_pat: str, fallback: str) -> str:
        m = re.search(sel_pat, css_text, re.I | re.S)
        if not m:
            return fallback
        pm = re.search(prop_pat, m.group(1), re.I)
        return normalize_hex(pm.group(1), fallback) if pm else fallback

    return {
        "th_bg": find_col(r"(?:table[^\n{]*\bth|\bth)\s*\{([^}]*)\}", r"background(?:-color)?\s*:\s*([^;]+)", "0F172A"),
        "th_fg": find_col(r"(?:table[^\n{]*\bth|\bth)\s*\{([^}]*)\}", r"(?:^|;)\s*color\s*:\s*([^;]+)", "FFFFFF"),
        "banner_bg": find_col(r"\.(?:header-banner|cover|hero|slide\.cover)\s*\{([^}]*)\}", r"background(?:-color)?\s*:\s*([^;]+)", "1E3A8A"),
        "box_bg": find_col(r"\.(?:highlight-box|card|callout|note)\s*\{([^}]*)\}", r"background(?:-color)?\s*:\s*([^;]+)", "EFF6FF"),
        "box_border": find_col(r"\.(?:highlight-box|card|callout|note)\s*\{([^}]*)\}", r"border[^;]*?(#[0-9a-fA-F]{3,6})", "2563EB"),
        "h_color": find_col(r"(?:h1|h2|\.slide-header\s+h2)\s*\{([^}]*)\}", r"(?:^|;)\s*color\s*:\s*([^;]+)", "1E3A8A"),
    }


def normalize_table_grid(raw_rows: List[List[Tuple[str, bool, int, int]]]) -> Tuple[List[List[Tuple[str, bool]]], List[str], int]:
    occupied = set()
    grid: List[Dict[int, Tuple[str, bool]]] = []
    merges: List[str] = []
    max_cols = 0

    for r_idx, tr in enumerate(raw_rows):
        row_map: Dict[int, Tuple[str, bool]] = {}
        c_idx = 0
        for txt, is_hdr, cs, rs in tr:
            while (r_idx, c_idx) in occupied:
                row_map.setdefault(c_idx, ("", is_hdr))
                c_idx += 1
            row_map[c_idx] = (txt, is_hdr)
            for dr in range(rs):
                for dc in range(cs):
                    if dr == 0 and dc == 0:
                        continue
                    occupied.add((r_idx + dr, c_idx + dc))
            if cs > 1 or rs > 1:
                merges.append(f"{col_letter(c_idx)}{r_idx + 1}:{col_letter(c_idx + cs - 1)}{r_idx + rs}")
            c_idx += cs
        while (r_idx, c_idx) in occupied:
            row_map.setdefault(c_idx, ("", False))
            c_idx += 1
        max_cols = max(max_cols, c_idx)
        grid.append(row_map)

    rect_rows: List[List[Tuple[str, bool]]] = []
    for row_map in grid:
        rect_rows.append([row_map.get(c, ("", False)) for c in range(max_cols)])
    return rect_rows, merges, max_cols


# ==============================================================================
# 3. محرك إخراج Excel (.xlsx) المحلي الفوري
# ==============================================================================


def html_to_excel_bytes(html: str) -> Tuple[bytes, int, int]:
    parser = FastHtmlDomExtractor()
    parser.feed(html or "")
    parser.close()
    palette = extract_css_palette("\n".join(parser.css_chunks))
    doc_title = clean_text("".join(parser.doc_title_parts)) or "البيانات"

    sheets: List[Dict[str, Any]] = []
    used_names = set()

    def unique_sheet_name(raw_name: str, idx: int) -> str:
        base = re.sub(r"[\\/?*\[\]:]", " ", clean_text(raw_name)).strip()[:28] or f"جدول_{idx}"
        cand = base
        sfx = 2
        while cand.lower() in used_names:
            cand = f"{base[:24]}_{sfx}"
            sfx += 1
        used_names.add(cand.lower())
        return cand

    for idx, tbl in enumerate(parser.tables, start=1):
        rect_rows, merges, max_cols = normalize_table_grid(tbl["rows"])
        if rect_rows and max_cols > 0:
            sheets.append({
                "name": unique_sheet_name(tbl.get("caption", ""), idx),
                "rows": rect_rows,
                "merges": merges,
                "max_cols": max_cols,
            })

    if not sheets:
        summary_rows: List[List[Tuple[str, bool]]] = [[("القسم / البند", True), ("التفاصيل / القيمة", True)]]
        for blk in parser.blocks:
            if blk.kind in ("heading", "banner"):
                summary_rows.append([(blk.text, True), ("", False)])
            elif blk.kind in ("paragraph", "card", "bullet") and blk.text:
                if ":" in blk.text and blk.text.index(":") < 40:
                    k, v = blk.text.split(":", 1)
                    summary_rows.append([(k.strip(), True), (v.strip(), False)])
                else:
                    summary_rows.append([("بند", False), (blk.text, False)])
        if len(summary_rows) == 1:
            summary_rows.append([(doc_title, False), ("لا توجد جداول", False)])
        sheets.append({"name": unique_sheet_name("ملخص_البيانات", 1), "rows": summary_rows, "merges": [], "max_cols": 2})

    shared_strings: List[str] = []
    ss_map: Dict[str, int] = {}

    def ss_idx(val: str) -> int:
        if val not in ss_map:
            ss_map[val] = len(shared_strings)
            shared_strings.append(val)
        return ss_map[val]

    th_bg = palette["th_bg"] or "0F172A"
    th_fg = "0F172A" if is_light_hex(th_bg) else "FFFFFF"

    styles_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><color rgb="FF0F172A"/><name val="Cairo"/></font>
    <font><b/><sz val="11"/><color rgb="FF{th_fg}"/><name val="Cairo"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF{th_bg}"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="5">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
</styleSheet>"""

    total_rows = 0
    sheet_xml_files: List[Tuple[str, str]] = []
    for s_idx, sh in enumerate(sheets, start=1):
        col_widths = [12] * sh["max_cols"]
        row_xmls: List[str] = []
        for r_idx, row in enumerate(sh["rows"]):
            total_rows += 1
            is_even = r_idx > 0 and r_idx % 2 == 0
            cells: List[str] = []
            for c_idx, (txt, is_hdr) in enumerate(row):
                ref = f"{col_letter(c_idx)}{r_idx + 1}"
                col_widths[c_idx] = min(52, max(col_widths[c_idx], len(txt) + 5))
                num_val = None if is_hdr else parse_number(txt)
                if num_val is not None:
                    style_id = 4 if is_even else 3
                    num_out = int(num_val) if num_val.is_integer() else num_val
                    cells.append(f'<c r="{ref}" s="{style_id}"><v>{num_out}</v></c>')
                else:
                    style_id = 1 if is_hdr else (2 if is_even else 0)
                    cells.append(f'<c r="{ref}" t="s" s="{style_id}"><v>{ss_idx(txt)}</v></c>')
            ht = 26 if r_idx == 0 else 21
            row_xmls.append(f'<row r="{r_idx + 1}" ht="{ht}" customHeight="1">{"".join(cells)}</row>')

        cols_xml = "".join(
            f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>' for i, w in enumerate(col_widths)
        )
        merges_xml = (
            f'<mergeCells count="{len(sh["merges"])}">'
            + "".join(f'<mergeCell ref="{m}"/>' for m in sh["merges"])
            + "</mergeCells>"
            if sh["merges"]
            else ""
        )
        ws_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews><sheetView rightToLeft="1" workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="21"/>
  <cols>{cols_xml}</cols>
  <sheetData>{"".join(row_xmls)}</sheetData>
  {merges_xml}
</worksheet>"""
        sheet_xml_files.append((f"xl/worksheets/sheet{s_idx}.xml", ws_xml))

    sst_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(shared_strings)}" uniqueCount="{len(shared_strings)}">'
        + "".join(f'<si><t xml:space="preserve">{xml_escape(s)}</t></si>' for s in shared_strings)
        + "</sst>"
    )
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
        + "".join(
            f'<sheet name="{xml_escape(sh["name"])}" sheetId="{i}" r:id="rId{i}"/>'
            for i, sh in enumerate(sheets, start=1)
        )
        + "</sheets></workbook>"
    )
    wb_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(
            f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
            for i in range(1, len(sheets) + 1)
        )
        + f'<Relationship Id="rId{len(sheets) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        + f'<Relationship Id="rId{len(sheets) + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        + "</Relationships>"
    )
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        + "".join(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            for i in range(1, len(sheets) + 1)
        )
        + "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_STORED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/sharedStrings.xml", sst_xml)
        for path_name, content in sheet_xml_files:
            zf.writestr(path_name, content)
    return buf.getvalue(), len(sheets), total_rows


# ==============================================================================
# 4. محرك إخراج Word (.docx) المحلي الفوري
# ==============================================================================


def html_to_word_bytes(
    html: str,
    font_family: str = "Cairo",
    font_size_pt: float = 12.0,
    margin_inches: float = 1.0,
    rtl: bool = True,
) -> Tuple[bytes, int]:
    parser = FastHtmlDomExtractor()
    parser.feed(html or "")
    parser.close()
    palette = extract_css_palette("\n".join(parser.css_chunks))
    doc_title = clean_text("".join(parser.doc_title_parts)) or "مستند Word احترافي"

    font = font_family or "Cairo"
    half_pts = max(16, min(56, round((font_size_pt or 12) * 2)))
    margin_twips = max(400, min(3200, round((margin_inches or 1.0) * 1440)))

    def p_pr(align: str = "right", before: int = 0, after: int = 120, fill: str = "", border: str = "") -> str:
        jc = "center" if align == "center" else ("left" if align == "left" else "right")
        bidi = "<w:bidi/>" if rtl else ""
        bdr = f'<w:pBdr><w:right w:val="single" w:sz="24" w:space="8" w:color="{border}"/></w:pBdr>' if border else ""
        shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>' if fill else ""
        return f'<w:pPr>{bidi}{bdr}{shd}<w:spacing w:before="{before}" w:after="{after}" w:line="276" w:lineRule="auto"/><w:jc w:val="{jc}"/></w:pPr>'

    def run_xml(text: str, bold: bool = False, size: int = half_pts, color: str = "0F172A") -> str:
        b_xml = "<w:b/><w:bCs/>" if bold else ""
        r_xml = "<w:rtl/>" if rtl else ""
        return (
            f'<w:r><w:rPr><w:rFonts w:ascii="{xml_escape(font)}" w:hAnsi="{xml_escape(font)}" w:cs="{xml_escape(font)}"/>'
            f'{b_xml}<w:color w:val="{color}"/><w:sz w:val="{size}"/><w:szCs w:val="{size}"/>{r_xml}</w:rPr>'
            f'<w:t xml:space="preserve">{xml_escape(text)}</w:t></w:r>'
        )

    parts: List[str] = []
    media: List[Tuple[str, str, bytes]] = []

    for blk in parser.blocks:
        if blk.kind == "banner":
            bg = blk.bg_hex or palette["banner_bg"]
            fg = "0F172A" if is_light_hex(bg) else "FFFFFF"
            parts.append(f'<w:p>{p_pr("center", 120, 160, fill=bg)}{run_xml(blk.text, True, half_pts + 8, fg)}</w:p>')
        elif blk.kind == "card":
            bg = blk.bg_hex or palette["box_bg"]
            br = blk.border_hex or palette["box_border"]
            parts.append(f'<w:p>{p_pr("right" if rtl else "left", 90, 140, fill=bg, border=br)}{run_xml(blk.text, False, half_pts, "1E293B")}</w:p>')
        elif blk.kind == "heading":
            sz = half_pts + (10 if blk.level == 1 else 5)
            al = "center" if blk.level == 1 else ("right" if rtl else "left")
            parts.append(f'<w:p>{p_pr(al, 180, 100)}{run_xml(blk.text, True, sz, palette["h_color"])}</w:p>')
        elif blk.kind == "bullet":
            parts.append(f'<w:p>{p_pr("right" if rtl else "left", 20, 80)}{run_xml("• " + blk.text, False, half_pts, "1E293B")}</w:p>')
        elif blk.kind == "paragraph":
            parts.append(f'<w:p>{p_pr("right" if rtl else "left", 40, 110)}{run_xml(blk.text, False, half_pts, "1E293B")}</w:p>')
        elif blk.kind == "table":
            rect_rows, _m, max_cols = normalize_table_grid(blk.rows)
            if not rect_rows or max_cols == 0:
                continue
            col_pct = 5000 // max(1, max_cols)
            th_bg = palette["th_bg"] or "0F172A"
            th_fg = "0F172A" if is_light_hex(th_bg) else "FFFFFF"
            rows_xml: List[str] = []
            for r_idx, row in enumerate(rect_rows):
                tcs: List[str] = []
                for cell_txt, is_hdr in row:
                    fill_hex = th_bg if (r_idx == 0 or is_hdr) else ("F8FAFC" if r_idx % 2 == 0 else "FFFFFF")
                    fg_hex = th_fg if (r_idx == 0 or is_hdr) else "0F172A"
                    al = "center" if (r_idx == 0 or is_hdr) else ("right" if rtl else "left")
                    tcs.append(
                        f'<w:tc><w:tcPr><w:tcW w:w="{col_pct}" w:type="pct"/>'
                        f'<w:shd w:val="clear" w:color="auto" w:fill="{fill_hex}"/><w:vAlign w:val="center"/></w:tcPr>'
                        f'<w:p>{p_pr(al, 20, 20)}{run_xml(cell_txt, r_idx == 0 or is_hdr, max(18, half_pts - 2), fg_hex)}</w:p></w:tc>'
                    )
                tr_pr = "<w:trPr><w:tblHeader/></w:trPr>" if r_idx == 0 else ""
                rows_xml.append(f'<w:tr>{tr_pr}{"".join(tcs)}</w:tr>')
            bidi_tbl = "<w:bidiVisual/>" if rtl else ""
            borders = (
                '<w:tblBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>'
                '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>'
                '<w:left w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>'
                '<w:right w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>'
                '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
                '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/></w:tblBorders>'
                '<w:tblCellMar><w:top w:w="90" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/>'
                '<w:left w:w="120" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar>'
            )
            parts.append(f'<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/>{bidi_tbl}{borders}</w:tblPr>{"".join(rows_xml)}</w:tbl>')
            parts.append(f'<w:p>{p_pr(after=100)}</w:p>')
        elif blk.kind == "image" and blk.image_data:
            m = re.match(r"^data:image/(png|jpeg|jpg|gif|webp);base64,(.+)$", blk.image_data, re.I)
            if m:
                try:
                    ext = "jpeg" if m.group(1).lower() == "jpg" else m.group(1).lower()
                    img_bytes = base64.b64decode(m.group(2))
                    idx = len(media) + 1
                    rid = f"rIdImg{idx}"
                    fname = f"image{idx}.{ext}"
                    media.append((rid, fname, img_bytes))
                    cx, cy = 480 * 9525, 270 * 9525
                    parts.append(
                        f'<w:p>{p_pr("center", 80, 140)}<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" '
                        f'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="{cx}" cy="{cy}"/>'
                        f'<wp:docPr id="{idx}" name="{fname}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                        f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                        f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                        f'<pic:nvPicPr><pic:cNvPr id="{idx}" name="{fname}"/><pic:cNvPicPr/></pic:nvPicPr>'
                        f'<pic:blipFill><a:blip r:embed="{rid}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>'
                        f'<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
                        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
                    )
                except Exception:
                    pass

    if not parts:
        parts.append(f'<w:p>{p_pr("center", 80, 140)}{run_xml(doc_title, True, half_pts + 8, "1E3A8A")}</w:p>')

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<w:body>{"".join(parts)}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        f'<w:pgMar w:top="{margin_twips}" w:right="{margin_twips}" w:bottom="{margin_twips}" w:left="{margin_twips}" w:header="708" w:footer="708" w:gutter="0"/>'
        f'{"<w:bidi/>" if rtl else ""}</w:sectPr></w:body></w:document>'
    )
    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(
            f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{fname}"/>'
            for rid, fname, _b in media
        )
        + "</Relationships>"
    )
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/>'
        '<Default Extension="gif" ContentType="image/gif"/><Default Extension="webp" ContentType="image/webp"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_STORED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/_rels/document.xml.rels", doc_rels)
        for _rid, fname, img_bytes in media:
            zf.writestr(f"word/media/{fname}", img_bytes)
    return buf.getvalue(), max(1, (len(parts) + 17) // 18)


# ==============================================================================
# 5. محرك إخراج PowerPoint (.pptx) المحلي الفوري (Pure-Python OOXML)
# ==============================================================================


def build_pptx_bytes(slides: List[Dict[str, Any]], theme_colors: Optional[Dict[str, str]] = None) -> bytes:
    c = theme_colors or EDU_CANVA_TEMPLATES[3]["colors"]
    primary = normalize_hex(c.get("primary", "#0F2942"), "0F2942")
    bg = normalize_hex(c.get("bg", "#F8FAFC"), "F8FAFC")
    accent = normalize_hex(c.get("accent", "#F59E0B"), "F59E0B")
    text_dark = normalize_hex(c.get("text_dark", "#0F172A"), "0F172A")
    text_light = normalize_hex(c.get("text_light", "#FFFFFF"), "FFFFFF")

    if not slides:
        slides = [{"title": "عرض تقديمي احترافي", "bullets": ["محتوى جاهز"]}]

    slide_xmls: List[str] = []
    for idx, sl in enumerate(slides):
        is_cover = idx == 0 or sl.get("slide_type") == "title"
        s_bg = primary if is_cover else bg
        s_title = clean_text(sl.get("title", f"شريحة {idx + 1}"))
        bullets = [clean_text(str(b)) for b in (sl.get("bullets") or []) if clean_text(str(b))][:12]
        body_text = "\n".join(f"• {b}" for b in bullets) if bullets else s_title

        title_color = text_light if is_cover else primary
        body_color = accent if is_cover else text_dark
        slide_xmls.append(f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="{s_bg}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="320000"/><a:ext cx="8229600" cy="820000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr rtlCol="1"/><a:lstStyle/><a:p><a:pPr algn="r" rtl="1"/><a:r><a:rPr lang="ar-SA" sz="2800" b="1"><a:solidFill><a:srgbClr val="{title_color}"/></a:solidFill></a:rPr><a:t>{xml_escape(s_title)}</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="1350000"/><a:ext cx="8229600" cy="3400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr rtlCol="1"/><a:lstStyle/>{"".join(f'<a:p><a:pPr algn="r" rtl="1"/><a:r><a:rPr lang="ar-SA" sz="1800"><a:solidFill><a:srgbClr val="{body_color}"/></a:solidFill></a:rPr><a:t>{xml_escape(line)}</a:t></a:r></a:p>' for line in body_text.splitlines())}</p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>""")

    pres_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/></p:sldMasterIdLst>'
        '<p:sldIdLst>'
        + "".join(f'<p:sldId id="{256 + i}" r:id="rIdS{i}"/>' for i in range(1, len(slide_xmls) + 1))
        + '</p:sldIdLst><p:sldSz cx="9144000" cy="5143500" type="screen16x9"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>'
    )
    pres_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rIdMaster" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
        + "".join(
            f'<Relationship Id="rIdS{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>'
            for i in range(1, len(slide_xmls) + 1)
        )
        + "</Relationships>"
    )
    master_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>'
        '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rIdLayout1"/></p:sldLayoutIdLst></p:sldMaster>'
    )
    master_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rIdLayout1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        "</Relationships>"
    )
    layout_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">'
        '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sldLayout>'
    )
    layout_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rIdMaster" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
        "</Relationships>"
    )
    slide_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        "</Relationships>"
    )
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
        + "".join(
            f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
            for i in range(1, len(slide_xmls) + 1)
        )
        + "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        "</Relationships>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_STORED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("ppt/presentation.xml", pres_xml)
        zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels)
        zf.writestr("ppt/slideMasters/slideMaster1.xml", master_xml)
        zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", master_rels)
        zf.writestr("ppt/slideLayouts/slideLayout1.xml", layout_xml)
        zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", layout_rels)
        for i, s_xml in enumerate(slide_xmls, start=1):
            zf.writestr(f"ppt/slides/slide{i}.xml", s_xml)
            zf.writestr(f"ppt/slides/_rels/slide{i}.xml.rels", slide_rels)
    return buf.getvalue()


def html_to_slides(html: str) -> List[Dict[str, Any]]:
    parser = FastHtmlDomExtractor()
    parser.feed(html or "")
    parser.close()
    title = clean_text("".join(parser.doc_title_parts)) or "عرض تقديمي"
    slides: List[Dict[str, Any]] = [{"title": title, "bullets": [title], "slide_type": "title"}]
    cur_heading = title
    cur_bullets: List[str] = []
    for blk in parser.blocks:
        if blk.kind in ("heading", "banner"):
            if cur_bullets:
                slides.append({"title": cur_heading, "bullets": cur_bullets[:8], "slide_type": "content"})
                cur_bullets = []
            cur_heading = blk.text or cur_heading
        elif blk.kind in ("bullet", "paragraph", "card") and blk.text:
            cur_bullets.append(blk.text[:180])
            if len(cur_bullets) >= 7:
                slides.append({"title": cur_heading, "bullets": cur_bullets, "slide_type": "content"})
                cur_bullets = []
    if cur_bullets:
        slides.append({"title": cur_heading, "bullets": cur_bullets, "slide_type": "content"})
    return slides


# ==============================================================================
# 6. دوال التخزين المحلي لقوالب كانفا وحسابات Google + مؤشرات الأداء
# ==============================================================================


def _read_json(path: Path, default: Any) -> Any:
    try:
        if path.exists():
            return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        pass
    return default


def _write_json(path: Path, data: Any) -> None:
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def build_pipeline_metrics(operation: str, elapsed_ms: int, word_count: int, items_count: int, provider: str) -> Dict[str, Any]:
    ms = max(2, int(elapsed_ms))
    return {
        "operation": operation,
        "provider": provider,
        "status": "done",
        "total_ms": ms,
        "word_count": max(1, word_count),
        "words_per_sec": round(max(1, word_count) / (ms / 1000.0)),
        "items_count": items_count,
        "stages": [
            {"key": "extract", "stage": "1. تحليل HTML محلياً", "shortName": "التحليل", "duration_ms": max(1, round(ms * 0.3)), "status": "done"},
            {"key": "ai", "stage": "2. تنسيق النصوص العربية", "shortName": "التنسيق", "duration_ms": max(1, round(ms * 0.25)), "status": "done"},
            {"key": "charts", "stage": "3. الجداول والألوان", "shortName": "الجداول", "duration_ms": max(1, round(ms * 0.25)), "status": "done"},
            {"key": "render", "stage": "4. التصدير الفوري", "shortName": "الإخراج", "duration_ms": max(1, round(ms * 0.2)), "status": "done"},
        ],
    }


def render_main_index_html() -> str:
    dist_index = BASE_DIR / "dist" / "index.html"
    root_index = BASE_DIR / "index.html"
    raw = root_index.read_text(encoding="utf-8") if root_index.exists() else dist_index.read_text(encoding="utf-8")
    raw = re.sub(r'<script\s+type="module"\s+src="/src/main\.tsx"\s*>\s*</script>', "", raw, flags=re.I)
    return raw.replace("</head>", "<script>window.__STANDALONE_FLASK__=true;</script></head>", 1)


def dispatch_api(method: str, path: str, body: Dict[str, Any], query: Dict[str, str]) -> Tuple[int, str, bytes]:
    """معالج موحد لجميع المسارات يعمل مع Flask ومع خادم HTTP المدمج."""
    # Pages & static files
    edu_routes = {
        "/performance_portfolio": "performance_portfolio.html",
        "/performance_witnesses": "performance_witnesses.html",
        "/school_reports": "school_reports.html",
        "/activities_portfolio": "activities_portfolio.html",
        "/school_activities_cards": "activities_portfolio.html",
        "/presentation_studio": "presentation_studio.html",
    }
    norm_path = path.rstrip("/") or "/"
    if method == "GET" and norm_path == "/":
        return 200, "text/html; charset=utf-8", render_main_index_html().encode("utf-8")
    if method == "GET" and norm_path in edu_routes:
        fp = EDU_TEMPLATES_DIR / edu_routes[norm_path]
        if fp.exists():
            return 200, "text/html; charset=utf-8", fp.read_bytes()
    if method == "GET" and path.startswith("/exam_editor"):
        rel = path[len("/exam_editor"):].lstrip("/") or "index.html"
        fp = (EXAM_EDITOR_DIR / rel).resolve()
        if str(fp).startswith(str(EXAM_EDITOR_DIR.resolve())) and fp.is_file():
            ctype = mimetypes.guess_type(str(fp))[0] or "application/octet-stream"
            return 200, ctype, fp.read_bytes()
    if method == "GET" and (path.startswith("/static/") or path.startswith("/assets/") or norm_path in ("/icon.svg", "/manifest.json", "/apple-touch-icon.png", "/sw.js", "/pwa-192x192.png", "/pwa-512x512.png")):
        rel = path.lstrip("/")
        for root_cand in (PUBLIC_DIR, BASE_DIR):
            fp = (root_cand / rel).resolve()
            if str(fp).startswith(str(root_cand.resolve())) and fp.is_file():
                ctype = mimetypes.guess_type(str(fp))[0] or "application/octet-stream"
                return 200, ctype, fp.read_bytes()

    # Fast local HTML -> Word
    if method == "POST" and norm_path in ("/api/studio/html_to_word", "/tools/html_to_word"):
        html_str = str(body.get("html") or "").strip()
        if not html_str:
            return 400, "application/json", json.dumps({"error": "محتوى HTML فارغ"}, ensure_ascii=False).encode("utf-8")
        t0 = time.perf_counter()
        raw_bytes, pages = html_to_word_bytes(
            html_str,
            font_family=str(body.get("font_family") or "Cairo"),
            font_size_pt=float(body.get("font_size") or 12),
            margin_inches=float(body.get("margin") or 1.0),
            rtl=body.get("rtl", True) is not False,
        )
        fname = sanitize_filename(str(body.get("filename") or "document"), "docx")
        (OUTPUTS_DIR / fname).write_bytes(raw_bytes)
        ms = max(2, int((time.perf_counter() - t0) * 1000))
        wc = len(re.sub(r"<[^>]+>", " ", html_str).split())
        res = {
            "success": True,
            "filename": fname,
            "download_url": f"/api/studio/download/{urllib.parse.quote(fname)}",
            "pages": pages,
            "pipeline_metrics": build_pipeline_metrics("تحويل محلي سريع HTML إلى Word", ms, wc, pages, "Python Fast OOXML"),
        }
        return 200, "application/json", json.dumps(res, ensure_ascii=False).encode("utf-8")

    # Fast local HTML -> Excel
    if method == "POST" and norm_path in ("/api/studio/html_to_excel", "/tools/html_to_excel"):
        html_str = str(body.get("html") or "").strip()
        if not html_str:
            return 400, "application/json", json.dumps({"error": "محتوى HTML فارغ"}, ensure_ascii=False).encode("utf-8")
        t0 = time.perf_counter()
        raw_bytes, sheets_cnt, rows_cnt = html_to_excel_bytes(html_str)
        fname = sanitize_filename(str(body.get("filename") or "excel_export"), "xlsx")
        (OUTPUTS_DIR / fname).write_bytes(raw_bytes)
        ms = max(2, int((time.perf_counter() - t0) * 1000))
        wc = len(re.sub(r"<[^>]+>", " ", html_str).split())
        res = {
            "success": True,
            "filename": fname,
            "download_url": f"/api/studio/download/{urllib.parse.quote(fname)}",
            "tables_count": sheets_cnt,
            "rows_count": rows_cnt,
            "pipeline_metrics": build_pipeline_metrics("تحويل محلي سريع HTML إلى Excel", ms, wc, sheets_cnt, "Python Fast OOXML"),
        }
        return 200, "application/json", json.dumps(res, ensure_ascii=False).encode("utf-8")

    # Text -> Word
    if method == "POST" and norm_path == "/api/studio/text_to_word":
        text = str(body.get("text") or "").strip()
        if not text:
            return 400, "application/json", json.dumps({"error": "النص فارغ"}, ensure_ascii=False).encode("utf-8")
        title = str(body.get("title") or "مستند احترافي")
        html_equiv = f"<h1>{html_lib.escape(title)}</h1>" + "".join(
            f"<p>{html_lib.escape(ln)}</p>" for ln in text.splitlines() if ln.strip()
        )
        raw_bytes, pages = html_to_word_bytes(html_equiv, font_family=str(body.get("font_name") or "Cairo"))
        fname = sanitize_filename(title, "docx")
        (OUTPUTS_DIR / fname).write_bytes(raw_bytes)
        return 200, "application/json", json.dumps({
            "success": True,
            "filename": fname,
            "download_url": f"/api/studio/download/{urllib.parse.quote(fname)}",
            "pages": pages,
        }, ensure_ascii=False).encode("utf-8")

    # HTML / Slides -> PPTX
    if method == "POST" and norm_path in ("/api/pptx/html_to_pptx", "/api/pptx/generate", "/api/pptx/canva/apply_template"):
        html_str = str(body.get("html") or "").strip()
        slides = body.get("slides") if isinstance(body.get("slides"), list) else []
        if html_str:
            slides = html_to_slides(html_str)
        elif not slides and body.get("text"):
            lines = [ln.strip() for ln in str(body["text"]).splitlines() if ln.strip()]
            slides = [{"title": str(body.get("title") or lines[0] if lines else "عرض تقديمي"), "bullets": lines[1:7] or lines[:5], "slide_type": "title"}]
        tid = str(body.get("canva_template_id") or body.get("template_id") or body.get("theme_color") or "")
        all_tpls = EDU_CANVA_TEMPLATES + _read_json(STUDIO_CANVA_CUSTOM_FILE, [])
        matched = next((t for t in all_tpls if t.get("id") == tid), None)
        pptx_bytes = build_pptx_bytes(slides, matched.get("colors") if matched else None)
        fname = sanitize_filename(str(body.get("title") or "presentation"), "pptx")
        (OUTPUTS_DIR / fname).write_bytes(pptx_bytes)
        return 200, "application/json", json.dumps({
            "success": True,
            "filename": fname,
            "download_url": f"/api/pptx/download/{urllib.parse.quote(fname)}",
            "slides": slides,
            "num_slides": len(slides),
            "theme_applied": (matched or {}).get("name", "الافتراضي"),
        }, ensure_ascii=False).encode("utf-8")

    # Download routes
    if method == "GET" and (path.startswith("/api/studio/download/") or path.startswith("/api/pptx/download/") or path.startswith("/tools/word/download/")):
        fname = Path(urllib.parse.unquote(path.rsplit("/", 1)[-1])).name
        fp = OUTPUTS_DIR / fname
        if not fp.is_file():
            return 404, "application/json", json.dumps({"error": "الملف غير موجود"}, ensure_ascii=False).encode("utf-8")
        ctype = mimetypes.guess_type(str(fp))[0] or "application/octet-stream"
        return 200, ctype, fp.read_bytes()

    # Canva & AI status endpoints
    if norm_path == "/api/pptx/ai_status":
        return 200, "application/json", json.dumps({"available": True, "provider": "Python Local Engine"}, ensure_ascii=False).encode("utf-8")
    if norm_path == "/api/pptx/canva/templates":
        custom = _read_json(STUDIO_CANVA_CUSTOM_FILE, [])
        accts = _read_json(GOOGLE_ACCOUNTS_FILE, {"accounts": [], "active_email": ""})
        return 200, "application/json", json.dumps({"success": True, "templates": EDU_CANVA_TEMPLATES + custom, **accts}, ensure_ascii=False).encode("utf-8")
    if norm_path == "/api/edu/canva/browse":
        fetched = _read_json(FETCHED_CANVA_FILE, [])
        return 200, "application/json", json.dumps({"success": True, "templates": EDU_CANVA_TEMPLATES + fetched, "fetched": fetched}, ensure_ascii=False).encode("utf-8")
    if norm_path == "/api/edu/canva/fetched":
        fetched = _read_json(FETCHED_CANVA_FILE, [])
        return 200, "application/json", json.dumps({"success": True, "fetched": fetched}, ensure_ascii=False).encode("utf-8")
    if norm_path == "/api/pptx/canva/google_accounts":
        accts = _read_json(GOOGLE_ACCOUNTS_FILE, {"accounts": [], "active_email": ""})
        return 200, "application/json", json.dumps({"success": True, **accts}, ensure_ascii=False).encode("utf-8")
    if norm_path == "/api/studio/html_to_video/example":
        return 200, "application/json", json.dumps({"success": True, "html": "<html><body><h1>مثال فيديو</h1></body></html>"}, ensure_ascii=False).encode("utf-8")

    return 404, "application/json", json.dumps({"error": f"المسار غير موجود: {path}"}, ensure_ascii=False).encode("utf-8")


# ==============================================================================
# 7. تطبيق Flask الرسمي (للتشغيل على Render أو محلياً) + البديل القياسي المدمج
# ==============================================================================

if HAS_FLASK:
    app = Flask(__name__)

    @app.route("/", methods=["GET"])
    def index_page() -> Response:
        return Response(render_main_index_html(), mimetype="text/html; charset=utf-8")

    @app.route("/<path:subpath>", methods=["GET", "POST", "DELETE", "PUT"])
    def catch_all_router(subpath: str) -> Response:
        req_path = "/" + subpath
        body: Dict[str, Any] = {}
        if request.method in ("POST", "PUT", "DELETE"):
            body = request.get_json(silent=True) or {}
        status, ctype, data = dispatch_api(request.method, req_path, body, dict(request.args))
        resp = Response(data, status=status, mimetype=ctype)
        if req_path.startswith(("/api/studio/download/", "/api/pptx/download/", "/tools/word/download/")) and status == 200:
            fname = Path(urllib.parse.unquote(req_path.rsplit("/", 1)[-1])).name
            resp.headers["Content-Disposition"] = f'attachment; filename="{fname}"'
        return resp
else:
    app = None  # سيتم التشغيل عبر خادم Python القياسي ThreadingHTTPServer


class _StdlibFallbackHandler(BaseHTTPRequestHandler):
    def _handle(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        query = dict(urllib.parse.parse_qsl(parsed.query))
        length = int(self.headers.get("Content-Length", "0") or "0")
        raw_body = self.rfile.read(length) if length > 0 else b""
        try:
            body = json.loads(raw_body.decode("utf-8")) if raw_body else {}
        except Exception:
            body = {}
        status, ctype, data = dispatch_api(self.command, parsed.path, body, query)
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        if parsed.path.startswith(("/api/studio/download/", "/api/pptx/download/", "/tools/word/download/")) and status == 200:
            fname = Path(urllib.parse.unquote(parsed.path.rsplit("/", 1)[-1])).name
            self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self) -> None:
        self._handle()

    def do_POST(self) -> None:
        self._handle()

    def do_DELETE(self) -> None:
        self._handle()


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    if HAS_FLASK and app is not None:
        print(f"Running Flask app on http://0.0.0.0:{port}")
        app.run(host="0.0.0.0", port=port, debug=False)
    else:
        print(f"Running standalone Python HTTP server on http://0.0.0.0:{port}")
        server = ThreadingHTTPServer(("0.0.0.0", port), _StdlibFallbackHandler)
        server.serve_forever()
