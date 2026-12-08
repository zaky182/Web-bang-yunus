from __future__ import annotations

import base64
import io
import re
from datetime import datetime

from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from config import ThemeSpec, get_theme
from models import ChartSpec, DeckOutline, KpiItem, SlideSpec, TableSpec

SLIDE_W = int(Inches(13.333))
SLIDE_H = int(Inches(7.5))
MARGIN_X = int(Inches(0.50))
CONTENT_W = SLIDE_W - (MARGIN_X * 2)  # 12.333 in

_XML_ILLEGAL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _emu(val: int | float) -> int:
    """Convert any EMU calculation to a strict OpenXML integer."""
    return int(round(float(val)))


def _dim(val: int | float, minimum: int = 1000) -> int:
    """Positive integer EMU dimension."""
    return max(int(round(float(val))), minimum)


def _clean_xml_text(text: str) -> str:
    if text is None:
        return ""
    return _XML_ILLEGAL_RE.sub("", str(text))

CHART_TYPE_MAP = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "area": XL_CHART_TYPE.AREA,
    "pie": XL_CHART_TYPE.PIE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
    "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
}


def _hex_to_rgb(hex_color: str) -> RGBColor:
    clean = hex_color.strip().lstrip("#")
    if len(clean) != 6 or not re.match(r"^[0-9a-fA-F]{6}$", clean):
        clean = "251E52"
    return RGBColor(int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16))


def _apply_accent_override(theme: ThemeSpec, accent_color: str | None) -> ThemeSpec:
    if not accent_color:
        return theme
    clean = accent_color.strip()
    if not re.match(r"^#[0-9a-fA-F]{6}$", clean):
        return theme
    palette = (theme.primary, clean) + tuple(
        c for c in theme.chart_palette if c.lower() not in (clean.lower(), theme.primary.lower())
    )[:4]
    return ThemeSpec(
        id=theme.id,
        name=theme.name,
        description=theme.description,
        is_dark=theme.is_dark,
        bg=theme.bg,
        surface=theme.surface,
        primary=theme.primary,
        accent=clean,
        text=theme.text,
        text_muted=theme.text_muted,
        border=theme.border,
        cover_bg=theme.cover_bg,
        cover_text=theme.cover_text,
        chart_palette=palette,
        font_heading=theme.font_heading,
        font_body=theme.font_body,
    )


def _decode_logo(logo_base64: str | None) -> tuple[bytes, float] | None:
    if not logo_base64:
        return None
    try:
        raw = logo_base64
        if "," in raw:
            raw = raw.split(",", 1)[1]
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


def _semantic_colors(theme: ThemeSpec) -> list[str]:
    """4 crisp semantic card/accent colors matching reference deck rhythm."""
    if theme.id == "corporate_raker":
        return [theme.primary, "#3B6EB5", theme.accent, "#0F8A5F"]
    pal = list(theme.chart_palette)
    while len(pal) < 4:
        pal.append(theme.accent)
    return pal[:4]


def _set_slide_bg(slide, hex_color: str) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = _hex_to_rgb(hex_color)


def _add_rect(
    slide,
    left,
    top,
    width,
    height,
    fill_hex: str,
    border_hex: str | None = None,
    rounded: bool = False,
    border_pt: float = 0.8,
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, _emu(left), _emu(top), _dim(width), _dim(height))
    if rounded:
        try:
            shape.adjustments[0] = 0.03
        except Exception:
            pass
    shape.fill.solid()
    shape.fill.fore_color.rgb = _hex_to_rgb(fill_hex)
    if border_hex:
        shape.line.color.rgb = _hex_to_rgb(border_hex)
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    return shape


def _add_pill_badge(
    slide,
    left,
    top,
    width,
    height,
    text: str,
    fill_hex: str,
    text_hex: str,
    font_name: str,
    font_size: float = 8.5,
    bold: bool = True,
):
    shape = _add_rect(slide, left, top, width, height, fill_hex, rounded=True)
    tf = shape.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.01)
    tf.margin_bottom = Inches(0.01)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = _clean_xml_text(text)
    r.font.name = font_name
    r.font.size = Pt(font_size)
    r.font.bold = bold
    r.font.color.rgb = _hex_to_rgb(text_hex)
    return shape


def _add_textbox(
    slide,
    left,
    top,
    width,
    height,
    text: str,
    font_name: str,
    font_size: float,
    color_hex: str,
    bold: bool = False,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP,
):
    tb = slide.shapes.add_textbox(_emu(left), _emu(top), _dim(width), _dim(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.01)
    tf.margin_bottom = Inches(0.01)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = _clean_xml_text(text)
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = _hex_to_rgb(color_hex)
    return tb


def _add_header_and_footer(
    slide,
    spec: SlideSpec,
    theme: ThemeSpec,
    deck_title: str,
    slide_num: int,
    total_slides: int,
    company_name: str | None,
    logo: tuple[bytes, float] | None,
) -> None:
    _set_slide_bg(slide, theme.bg)

    # Dual-tone top accent stripe (82% primary + 18% accent) — signature Corporate Raker look
    _add_rect(slide, Inches(0), Inches(0), Inches(10.95), Inches(0.07), theme.primary)
    _add_rect(slide, Inches(10.95), Inches(0), SLIDE_W - Inches(10.95), Inches(0.07), theme.accent)

    # Full-width clean white/surface header band
    header_fill = theme.surface
    _add_rect(slide, Inches(0), Inches(0.07), SLIDE_W, Inches(1.03), header_fill)
    _add_rect(slide, Inches(0), Inches(1.10), SLIDE_W, Inches(0.012), theme.border)

    # Eyebrow / Section label
    eyebrow = spec.section_label.upper() if spec.section_label else f"{slide_num - 1:02d}  |  ANALISIS DATA"
    _add_textbox(
        slide,
        MARGIN_X,
        Inches(0.15),
        Inches(9.8),
        Inches(0.22),
        eyebrow,
        theme.font_body,
        8.5,
        theme.accent,
        bold=True,
    )

    # Slide Title
    _add_textbox(
        slide,
        MARGIN_X,
        Inches(0.36),
        Inches(10.5),
        Inches(0.40),
        spec.title,
        theme.font_heading,
        19.5,
        theme.text,
        bold=True,
    )

    # Action Subtitle
    if spec.subtitle:
        _add_textbox(
            slide,
            MARGIN_X,
            Inches(0.77),
            Inches(10.6),
            Inches(0.28),
            spec.subtitle,
            theme.font_body,
            9.5,
            theme.text_muted,
        )

    # Logo top-right inside header band
    if logo:
        logo_bytes, aspect = logo
        max_h = Inches(0.50)
        max_w = Inches(1.48)
        w = max_h * aspect
        h = max_h
        if w > max_w:
            w = max_w
            h = max_w / aspect
        slide.shapes.add_picture(
            io.BytesIO(logo_bytes),
            _emu(SLIDE_W - MARGIN_X - w),
            _emu(Inches(0.28)),
            width=_dim(w),
            height=_dim(h),
        )

    # Footer divider + metadata + tinted page number pill (e.g. "02 / 12")
    _add_rect(slide, MARGIN_X, Inches(7.12), CONTENT_W, Inches(0.012), theme.border)
    left_footer = f"{company_name}  |  {deck_title}" if company_name else deck_title
    _add_textbox(
        slide,
        MARGIN_X,
        Inches(7.17),
        Inches(9.5),
        Inches(0.24),
        left_footer,
        theme.font_body,
        8.0,
        theme.text_muted,
    )
    pill_bg = "#ECEAF7" if not theme.is_dark else theme.surface
    pill_fg = theme.primary
    _add_pill_badge(
        slide,
        Inches(12.15),
        Inches(7.16),
        Inches(0.68),
        Inches(0.24),
        f"{slide_num:02d} / {total_slides:02d}",
        pill_bg,
        pill_fg,
        theme.font_body,
        8.0,
        bold=True,
    )


def _render_kpi_row(
    slide,
    kpis: list[KpiItem],
    theme: ThemeSpec,
    top,
    height,
) -> None:
    items = kpis[:4]
    if not items:
        return
    n = len(items)
    gap = Inches(0.20)
    card_w = (CONTENT_W - gap * (n - 1)) / n
    sem = _semantic_colors(theme)

    for i, kpi in enumerate(items):
        x = MARGIN_X + i * (card_w + gap)
        accent_c = sem[i % len(sem)]
        _add_rect(slide, x, top, card_w, height, theme.surface, theme.border, rounded=True)
        # Left vertical colored indicator bar (signature reference pattern!)
        _add_rect(slide, x + Inches(0.09), top + Inches(0.12), Inches(0.06), height - Inches(0.24), accent_c)

        _add_textbox(
            slide,
            x + Inches(0.24),
            top + Inches(0.10),
            card_w - Inches(0.34),
            Inches(0.22),
            kpi.label.upper(),
            theme.font_body,
            7.9,
            theme.text_muted,
            bold=True,
        )
        _add_textbox(
            slide,
            x + Inches(0.24),
            top + Inches(0.30),
            card_w - Inches(0.34),
            Inches(0.40),
            kpi.value,
            theme.font_heading,
            19.0,
            accent_c if not theme.is_dark else theme.text,
            bold=True,
        )
        sub_note = kpi.delta or kpi.note or ""
        if sub_note:
            note_color = "#0F8A5F" if (kpi.delta and "+" in kpi.delta) else theme.text_muted
            _add_textbox(
                slide,
                x + Inches(0.24),
                top + height - Inches(0.28),
                card_w - Inches(0.34),
                Inches(0.22),
                sub_note,
                theme.font_body,
                8.1,
                note_color,
            )


def _add_native_chart(slide, chart_spec: ChartSpec, left, top, width, height, theme: ThemeSpec) -> None:
    chart_data = CategoryChartData()
    chart_data.categories = [_clean_xml_text(c) for c in chart_spec.categories]
    for s in chart_spec.series:
        clean_vals = [float(v) if v is not None else 0.0 for v in s.values]
        chart_data.add_series(_clean_xml_text(s.name), clean_vals)

    xl_type = CHART_TYPE_MAP.get(chart_spec.chart_type, XL_CHART_TYPE.COLUMN_CLUSTERED)
    chart_shape = slide.shapes.add_chart(xl_type, _emu(left), _emu(top), _dim(width), _dim(height), chart_data)
    chart = chart_shape.chart

    # Inner chart title disabled because the card header already renders a crisp title + subtitle!
    chart.has_title = False

    is_pie_like = chart_spec.chart_type in ("pie", "doughnut")
    chart.has_legend = is_pie_like or len(chart_spec.series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = theme.font_body
        chart.legend.font.size = Pt(8.5)
        chart.legend.font.color.rgb = _hex_to_rgb(theme.text_muted)

    palette = theme.chart_palette
    for idx, series in enumerate(chart.series):
        color = _hex_to_rgb(palette[idx % len(palette)])
        if is_pie_like:
            for p_idx, point in enumerate(series.points):
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = _hex_to_rgb(palette[p_idx % len(palette)])
        elif chart_spec.chart_type == "line":
            series.format.line.color.rgb = color
            series.format.line.width = Pt(2.4)
        else:
            # For single-series column/bar, highlight the last or max bar in accent for executive punch!
            if len(chart.series) == 1 and len(series.points) >= 3:
                vals = chart_spec.series[0].values
                max_i = max(range(len(vals)), key=lambda k: vals[k])
                for p_idx, point in enumerate(series.points):
                    point.format.fill.solid()
                    point.format.fill.fore_color.rgb = _hex_to_rgb(
                        theme.accent if p_idx == max_i else theme.primary
                    )
            else:
                series.format.fill.solid()
                series.format.fill.fore_color.rgb = color

    plot = chart.plots[0]
    plot.has_data_labels = True
    data_labels = plot.data_labels
    data_labels.font.name = theme.font_body
    data_labels.font.size = Pt(8.5)
    data_labels.font.color.rgb = _hex_to_rgb(theme.text)
    if is_pie_like:
        data_labels.show_percentage = True
        data_labels.show_value = False
        data_labels.number_format = "0.0%"
    else:
        data_labels.show_value = len(chart_spec.categories) <= 8 and len(chart_spec.series) <= 2

    if not is_pie_like:
        try:
            cat_axis = chart.category_axis
            cat_axis.tick_labels.font.name = theme.font_body
            cat_axis.tick_labels.font.size = Pt(8.5)
            cat_axis.tick_labels.font.color.rgb = _hex_to_rgb(theme.text_muted)
            cat_axis.has_major_gridlines = False
        except Exception:
            pass
        try:
            val_axis = chart.value_axis
            val_axis.tick_labels.font.name = theme.font_body
            val_axis.tick_labels.font.size = Pt(8.0)
            val_axis.tick_labels.font.color.rgb = _hex_to_rgb(theme.text_muted)
            val_axis.has_major_gridlines = True
            val_axis.major_gridlines.format.line.color.rgb = _hex_to_rgb(theme.border)
        except Exception:
            pass


def _render_chart_card(
    slide,
    chart_spec: ChartSpec,
    left,
    top,
    width,
    height,
    theme: ThemeSpec,
    tick_color: str,
) -> None:
    """White card with vertical tick bar + bold 10.5pt title + 8.2pt insight subtitle + native chart."""
    _add_rect(slide, left, top, width, height, theme.surface, theme.border, rounded=True)
    _add_rect(slide, left + Inches(0.16), top + Inches(0.13), Inches(0.06), Inches(0.22), tick_color)

    _add_textbox(
        slide,
        left + Inches(0.28),
        top + Inches(0.11),
        width - Inches(0.42),
        Inches(0.25),
        chart_spec.title or "Grafik Analisis",
        theme.font_heading,
        10.5,
        theme.text,
        bold=True,
    )

    subtitle_text = chart_spec.subtitle or (
        f"Sumber data: {chart_spec.source_sheet}" if chart_spec.source_sheet else ""
    )
    if subtitle_text:
        _add_textbox(
            slide,
            left + Inches(0.28),
            top + Inches(0.34),
            width - Inches(0.42),
            Inches(0.22),
            subtitle_text,
            theme.font_body,
            8.2,
            theme.text_muted,
        )
        chart_top = top + Inches(0.58)
        chart_h = height - Inches(0.68)
    else:
        chart_top = top + Inches(0.42)
        chart_h = height - Inches(0.52)

    _add_native_chart(
        slide,
        chart_spec,
        left + Inches(0.14),
        chart_top,
        width - Inches(0.28),
        max(chart_h, Inches(1.4)),
        theme,
    )


def _render_table_card(
    slide,
    table_spec: TableSpec,
    left,
    top,
    width,
    height,
    theme: ThemeSpec,
    max_rows: int = 6,
) -> None:
    _add_rect(slide, left, top, width, height, theme.surface, theme.border, rounded=True)
    headers = table_spec.headers[:8]
    rows = table_spec.rows[:max_rows]
    n_rows = len(rows) + 1
    n_cols = len(headers)
    if n_cols == 0:
        return

    inner_h = height - Inches(0.20)
    tbl_shape = slide.shapes.add_table(
        n_rows,
        n_cols,
        _emu(left + Inches(0.15)),
        _emu(top + Inches(0.10)),
        _dim(width - Inches(0.30)),
        _dim(inner_h),
    )
    tbl = tbl_shape.table

    for c_idx, h_text in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = _hex_to_rgb(theme.primary)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if c_idx <= 1 else PP_ALIGN.RIGHT
        r = p.add_run()
        r.text = _clean_xml_text(str(h_text).upper())
        r.font.name = theme.font_heading
        r.font.size = Pt(8.5)
        r.font.bold = True
        r.font.color.rgb = _hex_to_rgb("#FFFFFF" if not theme.is_dark else "#0F172A")

    for r_idx, row_vals in enumerate(rows, start=1):
        is_total = bool(row_vals) and any(
            k in str(row_vals[0]).lower() for k in ("total", "jumlah", "grand")
        )
        bg_hex = (
            ("#ECEAF7" if not theme.is_dark else theme.border)
            if is_total
            else (theme.surface if r_idx % 2 == 1 else theme.bg)
        )
        for c_idx in range(n_cols):
            val = row_vals[c_idx] if c_idx < len(row_vals) else ""
            cell = tbl.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _hex_to_rgb(bg_hex)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_idx <= 1 else PP_ALIGN.RIGHT
            r = p.add_run()
            r.text = _clean_xml_text(str(val))
            r.font.name = theme.font_body
            r.font.size = Pt(8.8)
            r.font.bold = is_total or c_idx == 0
            r.font.color.rgb = _hex_to_rgb(theme.text)


def _split_bullet_title(text: str) -> tuple[str, str]:
    """Splits 'Judul Singkat: Penjelasan detail...' into (heading, body) for numbered cards."""
    for sep in (": ", " — ", " - "):
        if sep in text:
            head, body = text.split(sep, 1)
            if 3 <= len(head) <= 58 and len(body) >= 8:
                return head.strip(), body.strip()
    words = text.split()
    if len(words) > 6:
        return " ".join(words[:5]), text
    return text, ""


def _render_numbered_focus_card(
    slide,
    bullets: list[str],
    left,
    top,
    width,
    height,
    theme: ThemeSpec,
    card_title: str = "Fokus & Temuan Utama",
    card_subtitle: str = "Poin prioritas berbasis analisis data",
) -> None:
    _add_rect(slide, left, top, width, height, theme.surface, theme.border, rounded=True)
    _add_rect(slide, left + Inches(0.16), top + Inches(0.13), Inches(0.06), Inches(0.22), theme.accent)
    _add_textbox(
        slide,
        left + Inches(0.28),
        top + Inches(0.11),
        width - Inches(0.42),
        Inches(0.26),
        card_title,
        theme.font_heading,
        10.5,
        theme.text,
        bold=True,
    )
    _add_textbox(
        slide,
        left + Inches(0.28),
        top + Inches(0.34),
        width - Inches(0.42),
        Inches(0.22),
        card_subtitle,
        theme.font_body,
        8.2,
        theme.text_muted,
    )

    items = bullets[:4]
    if not items:
        return
    n = len(items)
    inner_top = top + Inches(0.64)
    avail_h = height - Inches(0.78)
    gap = Inches(0.12)
    item_h = (avail_h - gap * (n - 1)) / n
    sem = [theme.accent, theme.primary, "#3B6EB5", "#0F8A5F"]

    for i, b in enumerate(items):
        y = inner_top + i * (item_h + gap)
        _add_rect(slide, left + Inches(0.18), y, width - Inches(0.36), item_h, theme.bg, theme.border, rounded=True)
        _add_pill_badge(
            slide,
            left + Inches(0.30),
            y + Inches(0.14),
            Inches(0.40),
            Inches(0.32),
            f"{i + 1:02d}",
            sem[i % len(sem)],
            "#FFFFFF",
            theme.font_heading,
            9.5,
            bold=True,
        )
        head, body = _split_bullet_title(b)
        if body:
            _add_textbox(
                slide,
                left + Inches(0.80),
                y + Inches(0.11),
                width - Inches(1.06),
                Inches(0.26),
                head,
                theme.font_heading,
                9.5,
                theme.text,
                bold=True,
            )
            _add_textbox(
                slide,
                left + Inches(0.80),
                y + Inches(0.38),
                width - Inches(1.06),
                max(item_h - Inches(0.44), Inches(0.35)),
                body,
                theme.font_body,
                8.3,
                theme.text_muted,
            )
        else:
            _add_textbox(
                slide,
                left + Inches(0.80),
                y + Inches(0.12),
                width - Inches(1.06),
                item_h - Inches(0.20),
                head,
                theme.font_body,
                9.2,
                theme.text,
            )


def _build_cover_slide(
    slide,
    spec: SlideSpec,
    theme: ThemeSpec,
    company_name: str | None,
    logo: tuple[bytes, float] | None,
):
    _set_slide_bg(slide, theme.cover_bg)

    # Right sidebar panel (#251E52 style) + crimson divider stripe
    panel_fill = theme.primary if not theme.is_dark else theme.surface
    _add_rect(slide, Inches(9.20), Inches(0), SLIDE_W - Inches(9.20), SLIDE_H, panel_fill)
    _add_rect(slide, Inches(9.02), Inches(0), Inches(0.18), SLIDE_H, theme.accent)
    _add_rect(slide, Inches(9.20), Inches(5.48), SLIDE_W - Inches(9.20), Inches(0.05), theme.accent)

    # White logo box in right panel (if logo uploaded)
    if logo:
        _add_rect(slide, Inches(9.65), Inches(0.68), Inches(3.20), Inches(1.26), "#FFFFFF", rounded=True)
        logo_bytes, aspect = logo
        max_h = Inches(0.90)
        max_w = Inches(2.70)
        w = max_h * aspect
        h = max_h
        if w > max_w:
            w = max_w
            h = max_w / aspect
        slide.shapes.add_picture(
            io.BytesIO(logo_bytes),
            _emu(Inches(9.65) + (Inches(3.20) - w) / 2),
            _emu(Inches(0.68) + (Inches(1.26) - h) / 2),
            width=_dim(w),
            height=_dim(h),
        )

    # Right sidebar: up to 3 dark KPI highlight cards
    kpi_top = Inches(2.25) if logo else Inches(1.05)
    sem = [theme.accent, "#3B6EB5", "#0F8A5F"]
    cover_kpis = spec.kpis[:3]
    for i, kpi in enumerate(cover_kpis):
        y = kpi_top + i * Inches(0.98)
        _add_rect(slide, Inches(9.65), y, Inches(3.20), Inches(0.84), theme.cover_bg, rounded=True)
        _add_rect(slide, Inches(9.74), y + Inches(0.13), Inches(0.07), Inches(0.58), sem[i % len(sem)])
        _add_textbox(slide, Inches(9.90), y + Inches(0.07), Inches(2.86), Inches(0.20), kpi.label.upper(), theme.font_body, 7.5, "#9AA3B8", bold=True)
        _add_textbox(slide, Inches(9.90), y + Inches(0.25), Inches(2.86), Inches(0.30), kpi.value, theme.font_heading, 14.0, "#FFFFFF", bold=True)
        if kpi.delta or kpi.note:
            _add_textbox(slide, Inches(9.90), y + Inches(0.56), Inches(2.86), Inches(0.22), kpi.delta or kpi.note or "", theme.font_body, 7.6, "#C5C9DC")

    # Right sidebar bottom footer block
    _add_textbox(
        slide,
        Inches(9.65),
        Inches(5.74),
        Inches(3.20),
        Inches(0.32),
        (company_name or "LAPORAN EKSEKUTIF").upper(),
        theme.font_heading,
        8.5,
        "#FFFFFF",
        bold=True,
    )
    _add_textbox(
        slide,
        Inches(9.65),
        Inches(6.06),
        Inches(3.20),
        Inches(0.95),
        spec.subtitle or "Ringkasan kinerja, analisis grafik, dan rencana kerja strategis berbasis data.",
        theme.font_body,
        8.2,
        "#B8BDD4",
    )

    # Left hero zone: Crimson pill badge + giant 40pt title + crimson underline + subtitle + bottom metadata
    badge_text = (spec.section_label or "RAPAT KERJA  |  LAPORAN EKSEKUTIF").upper()
    _add_pill_badge(slide, Inches(0.78), Inches(1.05), Inches(3.35), Inches(0.36), badge_text, theme.accent, "#FFFFFF", theme.font_body, 8.8, bold=True)

    _add_textbox(
        slide,
        Inches(0.78),
        Inches(1.78),
        Inches(7.80),
        Inches(1.70),
        spec.title,
        theme.font_heading,
        40.0,
        theme.cover_text,
        bold=True,
    )
    _add_rect(slide, Inches(0.78), Inches(3.62), Inches(1.65), Inches(0.08), theme.accent)

    if spec.subtitle:
        _add_textbox(
            slide,
            Inches(0.78),
            Inches(3.98),
            Inches(7.60),
            Inches(1.15),
            spec.subtitle,
            theme.font_body,
            13.5,
            "#D2D7E8",
        )

    # Bottom metadata bar
    _add_rect(slide, Inches(0.78), Inches(6.22), Inches(7.60), Inches(0.015), "#362E6E")
    _add_textbox(slide, Inches(0.78), Inches(6.38), Inches(3.60), Inches(0.24), "UNIT / ORGANISASI", theme.font_body, 7.8, "#9AA3B8", bold=True)
    _add_textbox(slide, Inches(0.78), Inches(6.60), Inches(3.60), Inches(0.30), company_name or "Manajemen & Tim Operasional", theme.font_heading, 10.5, "#FFFFFF", bold=True)

    _add_textbox(slide, Inches(4.75), Inches(6.38), Inches(3.60), Inches(0.24), "TANGGAL PAPARAN", theme.font_body, 7.8, "#9AA3B8", bold=True)
    _add_textbox(slide, Inches(4.75), Inches(6.60), Inches(3.60), Inches(0.30), datetime.now().strftime("%d %B %Y"), theme.font_heading, 10.5, "#FFFFFF", bold=True)


def _build_executive_dashboard_slide(slide, spec: SlideSpec, theme: ThemeSpec):
    """Slide 2 style: Top 4 KPI cards + Bottom Left main chart card + Bottom Right 3 numbered focus cards."""
    y_cursor = Inches(1.24)
    if spec.kpis:
        _render_kpi_row(slide, spec.kpis, theme, top=y_cursor, height=Inches(1.06))
        y_cursor += Inches(1.22)

    body_h = Inches(6.98) - y_cursor
    if spec.chart:
        left_w = Inches(7.55) if spec.bullets else CONTENT_W
        _render_chart_card(slide, spec.chart, MARGIN_X, y_cursor, left_w, body_h, theme, theme.primary)
        if spec.bullets:
            right_x = MARGIN_X + left_w + Inches(0.20)
            right_w = CONTENT_W - left_w - Inches(0.20)
            _render_numbered_focus_card(
                slide,
                spec.bullets,
                right_x,
                y_cursor,
                right_w,
                body_h,
                theme,
                card_title="Agenda & Fokus Utama",
                card_subtitle="Prioritas eksekusi berbasis temuan data",
            )
    else:
        _render_numbered_focus_card(slide, spec.bullets, MARGIN_X, y_cursor, CONTENT_W, body_h, theme)


def _build_table_two_charts_slide(slide, spec: SlideSpec, theme: ThemeSpec):
    """Slides 3, 4, 6, 7, 9 style: Top compact table card + Bottom 2 side-by-side chart cards."""
    y_cursor = Inches(1.24)
    if spec.table and spec.table.headers:
        tbl_h = Inches(2.14)
        _render_table_card(slide, spec.table, MARGIN_X, y_cursor, CONTENT_W, tbl_h, theme, max_rows=5)
        y_cursor += tbl_h + Inches(0.16)

    chart_h = Inches(6.98) - y_cursor
    gap = Inches(0.25)
    half_w = (CONTENT_W - gap) / 2

    if spec.chart and spec.secondary_chart:
        _render_chart_card(slide, spec.chart, MARGIN_X, y_cursor, half_w, chart_h, theme, theme.primary)
        _render_chart_card(slide, spec.secondary_chart, MARGIN_X + half_w + gap, y_cursor, half_w, chart_h, theme, theme.accent)
    elif spec.chart:
        if spec.bullets:
            left_w = Inches(7.55)
            _render_chart_card(slide, spec.chart, MARGIN_X, y_cursor, left_w, chart_h, theme, theme.primary)
            _render_numbered_focus_card(
                slide,
                spec.bullets,
                MARGIN_X + left_w + Inches(0.20),
                y_cursor,
                CONTENT_W - left_w - Inches(0.20),
                chart_h,
                theme,
            )
        else:
            _render_chart_card(slide, spec.chart, MARGIN_X, y_cursor, CONTENT_W, chart_h, theme, theme.primary)


def _build_kpi_table_charts_slide(slide, spec: SlideSpec, theme: ThemeSpec):
    """Slides 5 & 8 style: Top 3-4 compact KPI cards + Middle table card + Bottom 2 chart cards."""
    y_cursor = Inches(1.24)
    if spec.kpis:
        _render_kpi_row(slide, spec.kpis, theme, top=y_cursor, height=Inches(0.92))
        y_cursor += Inches(1.04)

    if spec.table and spec.table.headers:
        tbl_h = Inches(1.74)
        _render_table_card(slide, spec.table, MARGIN_X, y_cursor, CONTENT_W, tbl_h, theme, max_rows=4)
        y_cursor += tbl_h + Inches(0.14)

    chart_h = Inches(6.98) - y_cursor
    gap = Inches(0.25)
    half_w = (CONTENT_W - gap) / 2
    if spec.chart and spec.secondary_chart:
        _render_chart_card(slide, spec.chart, MARGIN_X, y_cursor, half_w, chart_h, theme, theme.primary)
        _render_chart_card(slide, spec.secondary_chart, MARGIN_X + half_w + gap, y_cursor, half_w, chart_h, theme, theme.accent)
    elif spec.chart:
        _render_chart_card(slide, spec.chart, MARGIN_X, y_cursor, CONTENT_W, chart_h, theme, theme.primary)


def _build_kpi_summary_slide(slide, spec: SlideSpec, theme: ThemeSpec):
    if spec.chart:
        _build_executive_dashboard_slide(slide, spec, theme)
        return
    y_cursor = Inches(1.28)
    if spec.kpis:
        _render_kpi_row(slide, spec.kpis, theme, top=y_cursor, height=Inches(1.28))
        y_cursor += Inches(1.48)
    body_h = Inches(6.96) - y_cursor
    if spec.bullets:
        _render_numbered_focus_card(
            slide,
            spec.bullets,
            MARGIN_X,
            y_cursor,
            CONTENT_W,
            body_h,
            theme,
            card_title="Ringkasan & Sorotan Eksekutif",
            card_subtitle="Temuan utama dari seluruh lembar kerja sumber",
        )


def _build_chart_insight_slide(slide, spec: SlideSpec, theme: ThemeSpec):
    top = Inches(1.26)
    body_h = Inches(5.72)
    if spec.chart:
        left_w = Inches(7.55) if spec.bullets else CONTENT_W
        _render_chart_card(slide, spec.chart, MARGIN_X, top, left_w, body_h, theme, theme.primary)
        if spec.bullets:
            _render_numbered_focus_card(
                slide,
                spec.bullets,
                MARGIN_X + left_w + Inches(0.20),
                top,
                CONTENT_W - left_w - Inches(0.20),
                body_h,
                theme,
                card_title="Analisis & Key Insights",
                card_subtitle="Poin penting di balik pergerakan grafik",
            )
    else:
        _build_recommendations_slide(slide, spec, theme)


def _build_two_charts_slide(slide, spec: SlideSpec, theme: ThemeSpec):
    top = Inches(1.26)
    chart_h = Inches(4.85) if spec.bullets else Inches(5.72)
    gap = Inches(0.25)
    half_w = (CONTENT_W - gap) / 2

    if spec.chart:
        _render_chart_card(slide, spec.chart, MARGIN_X, top, half_w, chart_h, theme, theme.primary)
    if spec.secondary_chart:
        _render_chart_card(slide, spec.secondary_chart, MARGIN_X + half_w + gap, top, half_w, chart_h, theme, theme.accent)

    if spec.bullets:
        strip_y = top + chart_h + Inches(0.15)
        strip_h = Inches(6.98) - strip_y
        _add_rect(slide, MARGIN_X, strip_y, CONTENT_W, strip_h, theme.surface, theme.border, rounded=True)
        _add_rect(slide, MARGIN_X + Inches(0.14), strip_y + Inches(0.14), Inches(0.06), strip_h - Inches(0.28), theme.accent)
        _add_textbox(
            slide,
            MARGIN_X + Inches(0.30),
            strip_y + Inches(0.08),
            CONTENT_W - Inches(0.45),
            strip_h - Inches(0.16),
            "  •  ".join(spec.bullets[:2]),
            theme.font_body,
            9.5,
            theme.text,
            valign=MSO_ANCHOR.MIDDLE,
        )


def _build_table_summary_slide(slide, spec: SlideSpec, theme: ThemeSpec):
    if not spec.table or not spec.table.headers:
        _build_recommendations_slide(slide, spec, theme)
        return
    top = Inches(1.26)
    tbl_h = Inches(4.55) if spec.bullets else Inches(5.70)
    _render_table_card(slide, spec.table, MARGIN_X, top, CONTENT_W, tbl_h, theme, max_rows=10)
    if spec.bullets:
        strip_y = top + tbl_h + Inches(0.16)
        strip_h = Inches(6.98) - strip_y
        _add_rect(slide, MARGIN_X, strip_y, CONTENT_W, strip_h, theme.surface, theme.border, rounded=True)
        _add_rect(slide, MARGIN_X + Inches(0.14), strip_y + Inches(0.14), Inches(0.06), strip_h - Inches(0.28), theme.accent)
        _add_textbox(
            slide,
            MARGIN_X + Inches(0.30),
            strip_y + Inches(0.08),
            CONTENT_W - Inches(0.45),
            strip_h - Inches(0.16),
            "  •  ".join(spec.bullets[:2]),
            theme.font_body,
            9.2,
            theme.text,
            valign=MSO_ANCHOR.MIDDLE,
        )


def _build_recommendations_slide(slide, spec: SlideSpec, theme: ThemeSpec):
    items = spec.bullets[:4] or ["Lanjutkan pemantauan metrik kunci secara berkala."]
    top = Inches(1.28)
    n = len(items)
    sem = _semantic_colors(theme)

    if n <= 3:
        gap = Inches(0.24)
        card_w = (CONTENT_W - gap * (n - 1)) / n
        card_h = Inches(5.65)
        for i, item in enumerate(items):
            x = MARGIN_X + i * (card_w + gap)
            c = sem[i % len(sem)]
            _add_rect(slide, x, top, card_w, card_h, theme.surface, theme.border, rounded=True)
            _add_rect(slide, x, top, card_w, Inches(0.08), c)
            _add_pill_badge(slide, x + Inches(0.24), top + Inches(0.30), Inches(0.54), Inches(0.40), f"{i + 1:02d}", c, "#FFFFFF", theme.font_heading, 12.0, bold=True)
            head, body = _split_bullet_title(item)
            _add_textbox(slide, x + Inches(0.24), top + Inches(0.88), card_w - Inches(0.48), Inches(0.65), head, theme.font_heading, 13.5, theme.text, bold=True)
            if body:
                _add_rect(slide, x + Inches(0.24), top + Inches(1.62), Inches(0.9), Inches(0.03), c)
                _add_textbox(slide, x + Inches(0.24), top + Inches(1.80), card_w - Inches(0.48), card_h - Inches(2.05), body, theme.font_body, 11.0, theme.text_muted)
    else:
        gap_x = Inches(0.24)
        gap_y = Inches(0.24)
        card_w = (CONTENT_W - gap_x) / 2
        card_h = (Inches(5.68) - gap_y) / 2
        for i, item in enumerate(items[:4]):
            col = i % 2
            row = i // 2
            x = MARGIN_X + col * (card_w + gap_x)
            y = top + row * (card_h + gap_y)
            c = sem[i % len(sem)]
            _add_rect(slide, x, y, card_w, card_h, theme.surface, theme.border, rounded=True)
            _add_rect(slide, x + Inches(0.10), y + Inches(0.16), Inches(0.07), card_h - Inches(0.32), c)
            _add_pill_badge(slide, x + Inches(0.28), y + Inches(0.22), Inches(0.48), Inches(0.34), f"{i + 1:02d}", c, "#FFFFFF", theme.font_heading, 10.5, bold=True)
            head, body = _split_bullet_title(item)
            _add_textbox(slide, x + Inches(0.88), y + Inches(0.22), card_w - Inches(1.10), Inches(0.45), head, theme.font_heading, 12.0, theme.text, bold=True)
            if body:
                _add_textbox(slide, x + Inches(0.28), y + Inches(0.76), card_w - Inches(0.52), card_h - Inches(0.92), body, theme.font_body, 10.2, theme.text_muted)


def _build_closing_slide(
    slide,
    spec: SlideSpec,
    theme: ThemeSpec,
    company_name: str | None,
    logo: tuple[bytes, float] | None,
):
    """Slide 15 'TERIMA KASIH' executive closing slide."""
    _set_slide_bg(slide, theme.cover_bg)
    panel_fill = theme.primary if not theme.is_dark else theme.surface

    _add_rect(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.12), theme.accent)
    _add_rect(slide, Inches(0), Inches(7.38), SLIDE_W, Inches(0.12), theme.accent)
    _add_rect(slide, Inches(0), Inches(0.12), Inches(0.35), Inches(7.26), panel_fill)
    _add_rect(slide, SLIDE_W - Inches(0.35), Inches(0.12), Inches(0.35), Inches(7.26), panel_fill)

    if logo:
        _add_rect(slide, Inches(5.06), Inches(0.86), Inches(3.22), Inches(1.22), "#FFFFFF", rounded=True)
        logo_bytes, aspect = logo
        max_h = Inches(0.88)
        max_w = Inches(2.65)
        w = max_h * aspect
        h = max_h
        if w > max_w:
            w = max_w
            h = max_w / aspect
        slide.shapes.add_picture(
            io.BytesIO(logo_bytes),
            _emu(Inches(5.06) + (Inches(3.22) - w) / 2),
            _emu(Inches(0.86) + (Inches(1.22) - h) / 2),
            width=_dim(w),
            height=_dim(h),
        )

    title_y = Inches(2.42) if logo else Inches(1.65)
    _add_textbox(
        slide,
        Inches(1.00),
        title_y,
        Inches(11.33),
        Inches(0.85),
        (spec.title or "TERIMA KASIH").upper(),
        theme.font_heading,
        42.0,
        "#FFFFFF",
        bold=True,
        align=PP_ALIGN.CENTER,
    )
    _add_rect(slide, Inches(5.85), title_y + Inches(0.92), Inches(1.63), Inches(0.07), theme.accent)

    if spec.subtitle:
        _add_textbox(
            slide,
            Inches(1.65),
            title_y + Inches(1.22),
            Inches(10.03),
            Inches(0.90),
            spec.subtitle,
            theme.font_body,
            16.5,
            "#E6EAF7",
            align=PP_ALIGN.CENTER,
        )

    # 3 Bottom highlight KPI cards
    cards = spec.kpis[:3]
    if cards:
        sem = [theme.accent, "#3B6EB5", "#0F8A5F"]
        card_w = Inches(3.25)
        gap = Inches(0.35)
        total_w = card_w * len(cards) + gap * (len(cards) - 1)
        start_x = (SLIDE_W - total_w) / 2
        for i, kpi in enumerate(cards):
            x = start_x + i * (card_w + gap)
            _add_rect(slide, x, Inches(5.15), card_w, Inches(1.06), panel_fill, rounded=True)
            _add_rect(slide, x + Inches(0.18), Inches(5.23), card_w - Inches(0.36), Inches(0.06), sem[i % len(sem)])
            _add_textbox(slide, x + Inches(0.15), Inches(5.36), card_w - Inches(0.30), Inches(0.38), kpi.value, theme.font_heading, 15.0, "#FFFFFF", bold=True, align=PP_ALIGN.CENTER)
            _add_textbox(slide, x + Inches(0.15), Inches(5.76), card_w - Inches(0.30), Inches(0.34), kpi.label, theme.font_body, 8.8, "#C2C8DD", align=PP_ALIGN.CENTER)

    footer_line = (spec.section_label or company_name or "RAPAT KERJA  •  PRESENTASI EKSEKUTIF").upper()
    _add_textbox(slide, Inches(1.00), Inches(6.68), Inches(11.33), Inches(0.34), footer_line, theme.font_body, 9.0, "#9AA3B8", bold=True, align=PP_ALIGN.CENTER)


def build_pptx_bytes(
    outline: DeckOutline,
    theme_id: str = "corporate_raker",
    accent_color: str | None = None,
    logo_base64: str | None = None,
    company_name: str | None = None,
) -> bytes:
    theme = _apply_accent_override(get_theme(theme_id), accent_color)
    logo = _decode_logo(logo_base64)

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    blank_layout = prs.slide_layouts[6]

    total = len(outline.slides)

    for idx, spec in enumerate(outline.slides, start=1):
        slide = prs.slides.add_slide(blank_layout)

        if spec.layout == "cover":
            _build_cover_slide(slide, spec, theme, company_name, logo)
        elif spec.layout == "closing":
            _build_closing_slide(slide, spec, theme, company_name, logo)
        else:
            _add_header_and_footer(
                slide,
                spec,
                theme,
                outline.deck_title,
                idx,
                total,
                company_name,
                logo,
            )
            if spec.layout == "executive_dashboard":
                _build_executive_dashboard_slide(slide, spec, theme)
            elif spec.layout == "table_two_charts":
                _build_table_two_charts_slide(slide, spec, theme)
            elif spec.layout == "kpi_table_charts":
                _build_kpi_table_charts_slide(slide, spec, theme)
            elif spec.layout == "kpi_summary":
                _build_kpi_summary_slide(slide, spec, theme)
            elif spec.layout == "chart_insight":
                _build_chart_insight_slide(slide, spec, theme)
            elif spec.layout == "two_charts":
                _build_two_charts_slide(slide, spec, theme)
            elif spec.layout == "table_summary":
                _build_table_summary_slide(slide, spec, theme)
            else:
                _build_recommendations_slide(slide, spec, theme)

        if spec.speaker_notes:
            slide.notes_slide.notes_text_frame.text = _clean_xml_text(spec.speaker_notes)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
