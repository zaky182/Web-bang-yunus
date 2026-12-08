"""High-level Corporate Raker PowerPoint design kit for Mode Pro (AI Code Designer).

Every coordinate and dimension is strictly converted to integer EMUs and all text is
sanitized for OpenXML 1.0 compliance so Microsoft PowerPoint never shows Repair dialogs.
"""
from __future__ import annotations

import base64
import io
import re
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from config import ThemeSpec, get_theme

_XML_ILLEGAL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

CHART_TYPE_MAP = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "area": XL_CHART_TYPE.AREA,
    "pie": XL_CHART_TYPE.PIE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
    "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
}

ALIGN_MAP = {
    "left": PP_ALIGN.LEFT,
    "center": PP_ALIGN.CENTER,
    "right": PP_ALIGN.RIGHT,
}


def emu(inches: float) -> int:
    return int(round(float(inches) * 914400))


def dim(inches: float, minimum_in: float = 0.01) -> int:
    return max(emu(inches), emu(minimum_in))


def clean_text(val: Any) -> str:
    if val is None:
        return ""
    return _XML_ILLEGAL_RE.sub("", str(val))


def rgb(hex_color: str) -> RGBColor:
    c = (hex_color or "251E52").strip().lstrip("#")
    if len(c) != 6 or not re.match(r"^[0-9a-fA-F]{6}$", c):
        c = "251E52"
    return RGBColor(int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16))


def validate_pptx_ooxml(path: str | Path) -> list[str]:
    """Strict OpenXML validation: checks XML well-formedness and strict integer EMU coords."""
    issues: list[str] = []
    with zipfile.ZipFile(path, "r") as z:
        for name in z.namelist():
            if not (name.endswith(".xml") or name.endswith(".rels")):
                continue
            try:
                root = etree.fromstring(z.read(name))
            except Exception as exc:
                issues.append(f"{name}: invalid XML ({exc})")
                continue
            for elem in root.iter():
                for attr in ("x", "y", "cx", "cy"):
                    val = elem.get(attr)
                    if val is not None:
                        if "." in val:
                            issues.append(f"{name}: float {attr}={val}")
                        else:
                            try:
                                n = int(val)
                                if attr in ("cx", "cy") and n < 0:
                                    issues.append(f"{name}: negative {attr}={val}")
                            except ValueError:
                                pass
    return issues


class DeckCanvas:
    """Ergonomic 16:9 executive deck builder in inches (13.333 x 7.500)."""

    W = 13.333
    H = 7.500

    def __init__(
        self,
        theme_id: str = "corporate_raker",
        accent_color: str | None = None,
        company_name: str | None = None,
        deck_title: str = "Presentasi Eksekutif",
        logo_base64: str | None = None,
    ):
        base = get_theme(theme_id)
        if accent_color and re.match(r"^#[0-9a-fA-F]{6}$", accent_color.strip()):
            ac = accent_color.strip()
            pal = (base.primary, ac) + tuple(
                c for c in base.chart_palette if c.lower() not in (ac.lower(), base.primary.lower())
            )[:4]
            self.theme = ThemeSpec(
                id=base.id,
                name=base.name,
                description=base.description,
                is_dark=base.is_dark,
                bg=base.bg,
                surface=base.surface,
                primary=base.primary,
                accent=ac,
                text=base.text,
                text_muted=base.text_muted,
                border=base.border,
                cover_bg=base.cover_bg,
                cover_text=base.cover_text,
                chart_palette=pal,
                font_heading=base.font_heading,
                font_body=base.font_body,
            )
        else:
            self.theme = base

        self.company_name = company_name or ""
        self.deck_title = deck_title
        self.logo = self._decode_logo(logo_base64)
        self.prs = Presentation()
        self.prs.slide_width = emu(self.W)
        self.prs.slide_height = emu(self.H)
        self._blank = self.prs.slide_layouts[6]
        self._content_slides: list[Any] = []

        # Semantic 4-color shortcuts for AI scripts
        self.PRIMARY = self.theme.primary
        self.ACCENT = self.theme.accent
        self.BLUE = "#3B6EB5"
        self.GREEN = "#0F8A5F"
        self.AMBER = "#D97706"
        self.BG = self.theme.bg
        self.SURFACE = self.theme.surface
        self.TEXT = self.theme.text
        self.MUTED = self.theme.text_muted
        self.BORDER = self.theme.border
        self.SEMANTIC = [self.PRIMARY, self.BLUE, self.ACCENT, self.GREEN]

    @staticmethod
    def _decode_logo(logo_base64: str | None) -> tuple[bytes, float] | None:
        if not logo_base64:
            return None
        try:
            raw = logo_base64.split(",", 1)[1] if "," in logo_base64 else logo_base64
            img_bytes = base64.b64decode(raw)
            with Image.open(io.BytesIO(img_bytes)) as img:
                w, h = img.size
                if w <= 0 or h <= 0:
                    return None
                buf = io.BytesIO()
                img.convert("RGBA").save(buf, format="PNG")
                return buf.getvalue(), w / h
        except Exception:
            return None

    def _bg(self, slide, hex_color: str):
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = rgb(hex_color)

    def rect(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        fill: str,
        border: str | None = None,
        rounded: bool = False,
        border_pt: float = 0.8,
    ):
        kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
        sh = slide.shapes.add_shape(kind, emu(x), emu(y), dim(w), dim(h))
        if rounded:
            try:
                sh.adjustments[0] = 0.03
            except Exception:
                pass
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(fill)
        if border:
            sh.line.color.rgb = rgb(border)
            sh.line.width = Pt(border_pt)
        else:
            sh.line.fill.background()
        return sh

    def pill(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        text: str,
        fill: str,
        text_color: str = "#FFFFFF",
        size: float = 8.5,
        bold: bool = True,
    ):
        sh = self.rect(slide, x, y, w, h, fill=fill, rounded=True)
        tf = sh.text_frame
        tf.word_wrap = False
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.05)
        tf.margin_right = Inches(0.05)
        tf.margin_top = Inches(0.01)
        tf.margin_bottom = Inches(0.01)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = clean_text(text)
        r.font.name = self.theme.font_body
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = rgb(text_color)
        return sh

    def text(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        content: str,
        size: float = 9.5,
        color: str | None = None,
        bold: bool = False,
        align: str = "left",
        valign: str = "top",
    ):
        tb = slide.shapes.add_textbox(emu(x), emu(y), dim(w), dim(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE if valign == "middle" else MSO_ANCHOR.TOP
        tf.margin_left = Inches(0.02)
        tf.margin_right = Inches(0.02)
        tf.margin_top = Inches(0.01)
        tf.margin_bottom = Inches(0.01)
        p = tf.paragraphs[0]
        p.alignment = ALIGN_MAP.get(align, PP_ALIGN.LEFT)
        r = p.add_run()
        r.text = clean_text(content)
        r.font.name = self.theme.font_heading if bold else self.theme.font_body
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = rgb(color or self.TEXT)
        return tb

    def add_cover_slide(
        self,
        title: str,
        subtitle: str = "",
        badge: str = "RAPAT KERJA  |  LAPORAN EKSEKUTIF",
        kpis: list[dict[str, str]] | None = None,
        meta_left_label: str = "UNIT / ORGANISASI",
        meta_left_value: str | None = None,
        meta_right_label: str = "TANGGAL PAPARAN",
        meta_right_value: str | None = None,
        sidebar_title: str | None = None,
        sidebar_note: str | None = None,
    ):
        slide = self.prs.slides.add_slide(self._blank)
        self._bg(slide, self.theme.cover_bg)
        panel_fill = self.PRIMARY if not self.theme.is_dark else self.SURFACE

        self.rect(slide, 9.20, 0.0, self.W - 9.20, self.H, fill=panel_fill)
        self.rect(slide, 9.02, 0.0, 0.18, self.H, fill=self.ACCENT)
        self.rect(slide, 9.20, 5.48, self.W - 9.20, 0.05, fill=self.ACCENT)

        if self.logo:
            self.rect(slide, 9.65, 0.68, 3.20, 1.26, fill="#FFFFFF", rounded=True)
            l_bytes, aspect = self.logo
            w = min(0.90 * aspect, 2.70)
            h = w / aspect
            slide.shapes.add_picture(
                io.BytesIO(l_bytes),
                emu(9.65 + (3.20 - w) / 2),
                emu(0.68 + (1.26 - h) / 2),
                width=dim(w),
                height=dim(h),
            )

        kpi_y = 2.25 if self.logo else 1.05
        sem = [self.ACCENT, self.BLUE, self.GREEN]
        for i, item in enumerate((kpis or [])[:3]):
            y = kpi_y + i * 0.98
            self.rect(slide, 9.65, y, 3.20, 0.84, fill=self.theme.cover_bg, rounded=True)
            self.rect(slide, 9.74, y + 0.13, 0.07, 0.58, fill=sem[i % len(sem)])
            self.text(slide, 9.90, y + 0.07, 2.86, 0.20, str(item.get("label", "")).upper(), size=7.5, color="#9AA3B8", bold=True)
            self.text(slide, 9.90, y + 0.25, 2.86, 0.30, str(item.get("value", "")), size=14.0, color="#FFFFFF", bold=True)
            note = item.get("note") or item.get("delta") or ""
            if note:
                self.text(slide, 9.90, y + 0.56, 2.86, 0.22, str(note), size=7.6, color="#C5C9DC")

        self.text(slide, 9.65, 5.74, 3.20, 0.30, (sidebar_title or self.company_name or "RINGKASAN EKSEKUTIF").upper(), size=8.5, color="#FFFFFF", bold=True)
        self.text(slide, 9.65, 6.06, 3.20, 0.95, sidebar_note or subtitle or "Materi paparan berbasis data terverifikasi.", size=8.2, color="#B8BDD4")

        self.pill(slide, 0.78, 1.05, 3.55, 0.36, badge.upper(), fill=self.ACCENT, text_color="#FFFFFF", size=8.6)
        self.text(slide, 0.78, 1.78, 7.80, 1.75, title, size=40.0, color=self.theme.cover_text, bold=True)
        self.rect(slide, 0.78, 3.62, 1.65, 0.08, fill=self.ACCENT)
        if subtitle:
            self.text(slide, 0.78, 3.96, 7.60, 1.15, subtitle, size=13.0, color="#D2D7E8")

        self.rect(slide, 0.78, 6.22, 7.60, 0.015, fill="#362E6E")
        self.text(slide, 0.78, 6.38, 3.60, 0.24, meta_left_label.upper(), size=7.8, color="#9AA3B8", bold=True)
        self.text(slide, 0.78, 6.60, 3.60, 0.30, meta_left_value or self.company_name or "Manajemen & Tim Operasional", size=10.5, color="#FFFFFF", bold=True)
        self.text(slide, 4.75, 6.38, 3.60, 0.24, meta_right_label.upper(), size=7.8, color="#9AA3B8", bold=True)
        self.text(slide, 4.75, 6.60, 3.60, 0.30, meta_right_value or datetime.now().strftime("%d %B %Y"), size=10.5, color="#FFFFFF", bold=True)
        return slide

    def add_content_slide(self, eyebrow: str, title: str, subtitle: str = ""):
        slide = self.prs.slides.add_slide(self._blank)
        self._bg(slide, self.BG)

        # Dual-tone top stripe + white header band
        self.rect(slide, 0.0, 0.0, 10.95, 0.07, fill=self.PRIMARY)
        self.rect(slide, 10.95, 0.0, self.W - 10.95, 0.07, fill=self.ACCENT)
        self.rect(slide, 0.0, 0.07, self.W, 1.03, fill=self.SURFACE)
        self.rect(slide, 0.0, 1.10, self.W, 0.012, fill=self.BORDER)

        self.text(slide, 0.50, 0.15, 9.80, 0.22, eyebrow.upper(), size=8.5, color=self.ACCENT, bold=True)
        self.text(slide, 0.50, 0.36, 10.50, 0.40, title, size=19.5, color=self.TEXT, bold=True)
        if subtitle:
            self.text(slide, 0.50, 0.77, 10.60, 0.28, subtitle, size=9.5, color=self.MUTED)

        if self.logo:
            l_bytes, aspect = self.logo
            w = min(0.50 * aspect, 1.48)
            h = w / aspect
            slide.shapes.add_picture(
                io.BytesIO(l_bytes),
                emu(self.W - 0.50 - w),
                emu(0.28),
                width=dim(w),
                height=dim(h),
            )

        self._content_slides.append(slide)
        return slide

    def add_closing_slide(
        self,
        title: str = "TERIMA KASIH",
        subtitle: str = "",
        kpis: list[dict[str, str]] | None = None,
        footer_line: str = "",
    ):
        slide = self.prs.slides.add_slide(self._blank)
        self._bg(slide, self.theme.cover_bg)
        panel_fill = self.PRIMARY if not self.theme.is_dark else self.SURFACE

        self.rect(slide, 0.0, 0.0, self.W, 0.12, fill=self.ACCENT)
        self.rect(slide, 0.0, 7.38, self.W, 0.12, fill=self.ACCENT)
        self.rect(slide, 0.0, 0.12, 0.35, 7.26, fill=panel_fill)
        self.rect(slide, self.W - 0.35, 0.12, 0.35, 7.26, fill=panel_fill)

        if self.logo:
            self.rect(slide, 5.06, 0.86, 3.22, 1.22, fill="#FFFFFF", rounded=True)
            l_bytes, aspect = self.logo
            w = min(0.88 * aspect, 2.65)
            h = w / aspect
            slide.shapes.add_picture(
                io.BytesIO(l_bytes),
                emu(5.06 + (3.22 - w) / 2),
                emu(0.86 + (1.22 - h) / 2),
                width=dim(w),
                height=dim(h),
            )

        title_y = 2.42 if self.logo else 1.65
        self.text(slide, 1.00, title_y, 11.33, 0.85, title.upper(), size=42.0, color="#FFFFFF", bold=True, align="center")
        self.rect(slide, 5.85, title_y + 0.92, 1.63, 0.07, fill=self.ACCENT)
        if subtitle:
            self.text(slide, 1.65, title_y + 1.22, 10.03, 0.90, subtitle, size=16.5, color="#E6EAF7", align="center")

        cards = (kpis or [])[:3]
        if cards:
            sem = [self.ACCENT, self.BLUE, self.GREEN]
            cw, gap = 3.25, 0.35
            total_w = cw * len(cards) + gap * (len(cards) - 1)
            sx = (self.W - total_w) / 2
            for i, k in enumerate(cards):
                x = sx + i * (cw + gap)
                self.rect(slide, x, 5.15, cw, 1.06, fill=panel_fill, rounded=True)
                self.rect(slide, x + 0.18, 5.23, cw - 0.36, 0.06, fill=sem[i % len(sem)])
                self.text(slide, x + 0.15, 5.36, cw - 0.30, 0.38, str(k.get("value", "")), size=15.0, color="#FFFFFF", bold=True, align="center")
                self.text(slide, x + 0.15, 5.76, cw - 0.30, 0.34, str(k.get("label", "")), size=8.8, color="#C2C8DD", align="center")

        fl = (footer_line or self.company_name or self.deck_title).upper()
        self.text(slide, 1.00, 6.68, 11.33, 0.34, fl, size=9.0, color="#9AA3B8", bold=True, align="center")
        return slide

    def card(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        title: str | None = None,
        subtitle: str | None = None,
        tick_color: str | None = None,
    ):
        """White bordered card with optional vertical tick bar, title, and subtitle. Returns inner_top_y."""
        self.rect(slide, x, y, w, h, fill=self.SURFACE, border=self.BORDER, rounded=True)
        if title:
            self.rect(slide, x + 0.16, y + 0.13, 0.06, 0.22, fill=tick_color or self.PRIMARY)
            self.text(slide, x + 0.28, y + 0.11, w - 0.42, 0.26, title, size=10.5, color=self.TEXT, bold=True)
            if subtitle:
                self.text(slide, x + 0.28, y + 0.34, w - 0.42, 0.22, subtitle, size=8.2, color=self.MUTED)
                return y + 0.60
            return y + 0.42
        return y + 0.12

    def kpi_card(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        label: str,
        value: str,
        note: str = "",
        color: str | None = None,
    ):
        c = color or self.PRIMARY
        self.rect(slide, x, y, w, h, fill=self.SURFACE, border=self.BORDER, rounded=True)
        self.rect(slide, x + 0.09, y + 0.12, 0.06, max(h - 0.24, 0.2), fill=c)
        self.text(slide, x + 0.24, y + 0.10, w - 0.34, 0.22, label.upper(), size=7.9, color=self.MUTED, bold=True)
        self.text(slide, x + 0.24, y + 0.30, w - 0.34, 0.38, value, size=18.5, color=c if not self.theme.is_dark else self.TEXT, bold=True)
        if note:
            nc = self.GREEN if "+" in note else self.MUTED
            self.text(slide, x + 0.24, y + h - 0.27, w - 0.34, 0.22, note, size=8.0, color=nc)

    def badge_item(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        badge: str,
        title: str,
        body: str = "",
        color: str | None = None,
    ):
        """Numbered or timeline sub-card (e.g. '01', '02', 'AGU', 'SEP')."""
        c = color or self.PRIMARY
        self.rect(slide, x, y, w, h, fill=self.BG, border=self.BORDER, rounded=True)
        bw = 0.56 if len(badge) >= 3 else 0.42
        self.pill(slide, x + 0.12, y + 0.13, bw, 0.30, badge.upper(), fill=c, text_color="#FFFFFF", size=8.2)
        tx = x + 0.12 + bw + 0.10
        tw = max(w - (bw + 0.32), 0.8)
        if body:
            self.text(slide, tx, y + 0.10, tw, 0.26, title, size=9.4, color=self.TEXT, bold=True)
            self.text(slide, tx, y + 0.36, tw, max(h - 0.42, 0.25), body, size=8.2, color=self.MUTED)
        else:
            self.text(slide, tx, y + 0.12, tw, max(h - 0.20, 0.25), title, size=8.8, color=self.TEXT)

    def table(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        headers: list[str],
        rows: list[list[Any]],
        merged_top_headers: list[tuple[str, int]] | None = None,
    ):
        """Corporate table with optional 2-row merged group headers (e.g. [('NO',1),('SALESMAN',1),('2026',2)])."""
        n_cols = len(headers)
        if n_cols == 0:
            return
        extra_hdr = 1 if merged_top_headers else 0
        n_rows = len(rows) + 1 + extra_hdr
        shape = slide.shapes.add_table(n_rows, n_cols, emu(x), emu(y), dim(w), dim(h))
        tbl = shape.table

        if merged_top_headers:
            col_cursor = 0
            for label, span in merged_top_headers:
                if col_cursor >= n_cols:
                    break
                end_c = min(col_cursor + max(span, 1) - 1, n_cols - 1)
                cell = tbl.cell(0, col_cursor)
                if end_c > col_cursor:
                    cell.merge(tbl.cell(0, end_c))
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(self.PRIMARY)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = cell.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER if end_c > col_cursor else PP_ALIGN.LEFT
                r = p.add_run()
                r.text = clean_text(label).upper()
                r.font.name = self.theme.font_heading
                r.font.size = Pt(8.2)
                r.font.bold = True
                r.font.color.rgb = rgb("#FFFFFF" if not self.theme.is_dark else "#0F172A")
                col_cursor = end_c + 1

        hdr_row = extra_hdr
        hdr_bg = self.BLUE if merged_top_headers else self.PRIMARY
        for c_idx, h_txt in enumerate(headers):
            cell = tbl.cell(hdr_row, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(hdr_bg)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_idx <= 1 else PP_ALIGN.RIGHT
            r = p.add_run()
            r.text = clean_text(h_txt).upper()
            r.font.name = self.theme.font_heading
            r.font.size = Pt(8.2)
            r.font.bold = True
            r.font.color.rgb = rgb("#FFFFFF" if not self.theme.is_dark else "#0F172A")

        for r_i, row_vals in enumerate(rows):
            r_idx = r_i + 1 + extra_hdr
            is_total = bool(row_vals) and any(
                k in str(row_vals[0]).lower() or (len(row_vals) > 1 and k in str(row_vals[1]).lower())
                for k in ("total", "jumlah", "grand")
            )
            bg = ("#ECEAF7" if not self.theme.is_dark else self.BORDER) if is_total else (self.SURFACE if r_i % 2 == 0 else self.BG)
            for c_idx in range(n_cols):
                val = row_vals[c_idx] if c_idx < len(row_vals) else ""
                cell = tbl.cell(r_idx, c_idx)
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(bg)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = cell.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT if c_idx <= 1 else PP_ALIGN.RIGHT
                r = p.add_run()
                r.text = clean_text(val)
                r.font.name = self.theme.font_body
                r.font.size = Pt(8.4)
                r.font.bold = is_total or c_idx == 0
                r.font.color.rgb = rgb(self.TEXT)

    def chart(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        chart_type: str,
        categories: list[str],
        series: list[tuple[str, list[float]]] | list[dict[str, Any]],
        highlight_max: bool = True,
    ):
        """Native editable PowerPoint chart with clean Corporate Raker styling."""
        if not categories or not series:
            return
        n_cat = len(categories)
        cd = CategoryChartData()
        cd.categories = [clean_text(c) for c in categories]

        parsed_series: list[tuple[str, list[float]]] = []
        for s in series:
            if isinstance(s, dict):
                name = clean_text(s.get("name", "Nilai"))
                vals = [float(v) if v is not None else 0.0 for v in s.get("values", [])[:n_cat]]
            else:
                name = clean_text(s[0])
                vals = [float(v) if v is not None else 0.0 for v in s[1][:n_cat]]
            while len(vals) < n_cat:
                vals.append(0.0)
            parsed_series.append((name, vals))

        is_pie = chart_type in ("pie", "doughnut")
        if is_pie:
            parsed_series = parsed_series[:1]
            if any(v < 0 for v in parsed_series[0][1]):
                chart_type = "column"
                is_pie = False

        for name, vals in parsed_series:
            cd.add_series(name, vals)

        xl_t = CHART_TYPE_MAP.get(chart_type, XL_CHART_TYPE.COLUMN_CLUSTERED)
        sh = slide.shapes.add_chart(xl_t, emu(x), emu(y), dim(w), dim(h), cd)
        ch = sh.chart
        ch.has_title = False
        ch.has_legend = is_pie or len(parsed_series) > 1
        if ch.has_legend:
            ch.legend.position = XL_LEGEND_POSITION.BOTTOM
            ch.legend.include_in_layout = False
            ch.legend.font.name = self.theme.font_body
            ch.legend.font.size = Pt(8.2)
            ch.legend.font.color.rgb = rgb(self.MUTED)

        pal = self.theme.chart_palette
        for idx, ser in enumerate(ch.series):
            if is_pie:
                for p_i, pt in enumerate(ser.points):
                    pt.format.fill.solid()
                    pt.format.fill.fore_color.rgb = rgb(pal[p_i % len(pal)])
            elif chart_type == "line":
                ser.format.line.color.rgb = rgb(pal[idx % len(pal)])
                ser.format.line.width = Pt(2.4)
            else:
                if highlight_max and len(parsed_series) == 1 and len(ser.points) >= 3:
                    vals = parsed_series[0][1]
                    max_i = max(range(len(vals)), key=lambda k: vals[k])
                    for p_i, pt in enumerate(ser.points):
                        pt.format.fill.solid()
                        pt.format.fill.fore_color.rgb = rgb(self.ACCENT if p_i == max_i else self.PRIMARY)
                else:
                    ser.format.fill.solid()
                    ser.format.fill.fore_color.rgb = rgb(pal[idx % len(pal)])

        plot = ch.plots[0]
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.font.name = self.theme.font_body
        dl.font.size = Pt(8.2)
        dl.font.color.rgb = rgb(self.TEXT)
        if is_pie:
            dl.show_percentage = True
            dl.show_value = False
            dl.number_format = "0.0%"
        else:
            dl.show_value = n_cat <= 8 and len(parsed_series) <= 2

        if not is_pie:
            try:
                ch.category_axis.tick_labels.font.name = self.theme.font_body
                ch.category_axis.tick_labels.font.size = Pt(8.2)
                ch.category_axis.tick_labels.font.color.rgb = rgb(self.MUTED)
                ch.category_axis.has_major_gridlines = False
            except Exception:
                pass
            try:
                ch.value_axis.tick_labels.font.name = self.theme.font_body
                ch.value_axis.tick_labels.font.size = Pt(7.8)
                ch.value_axis.tick_labels.font.color.rgb = rgb(self.MUTED)
                ch.value_axis.has_major_gridlines = True
                ch.value_axis.major_gridlines.format.line.color.rgb = rgb(self.BORDER)
            except Exception:
                pass

    def _stamp_footers(self):
        total = len(self.prs.slides)
        left_footer = f"{self.company_name}  |  {self.deck_title}" if self.company_name else self.deck_title
        pill_bg = "#ECEAF7" if not self.theme.is_dark else self.SURFACE
        for idx, slide in enumerate(self.prs.slides, start=1):
            if slide not in self._content_slides:
                continue
            self.rect(slide, 0.50, 7.12, self.W - 1.00, 0.012, fill=self.BORDER)
            self.text(slide, 0.50, 7.17, 9.50, 0.24, left_footer, size=8.0, color=self.MUTED)
            self.pill(slide, 12.15, 7.16, 0.68, 0.24, f"{idx:02d} / {total:02d}", fill=pill_bg, text_color=self.PRIMARY, size=8.0)

    def save(self, out_path: str | Path) -> None:
        self._stamp_footers()
        self.prs.save(str(out_path))
