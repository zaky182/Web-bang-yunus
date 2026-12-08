from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from typing import Any

from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE

from models import ChartSeries, ChartSpec, ChartType, SheetPreview, TableSpec


def _map_xl_chart_type(xl_type: Any) -> ChartType:
    name = str(xl_type).upper()
    if "PIE" in name:
        return "pie"
    if "DOUGHNUT" in name:
        return "doughnut"
    if "LINE" in name:
        return "line"
    if "AREA" in name:
        return "area"
    if "BAR" in name and "COLUMN" not in name:
        return "bar"
    if "STACKED" in name:
        return "stacked_column"
    return "column"


@dataclass
class ExtractedSlide:
    slide_number: int
    title: str
    subtitle: str
    bullets: list[str] = field(default_factory=list)
    charts: list[ChartSpec] = field(default_factory=list)
    tables: list[TableSpec] = field(default_factory=list)
    speaker_notes: str = ""


@dataclass
class ParsedPresentation:
    filename: str
    slides: list[ExtractedSlide]

    def to_previews(self) -> list[SheetPreview]:
        """Reuse SheetPreview structure to display slide summary badges in UI."""
        previews: list[SheetPreview] = []
        for s in self.slides:
            features: list[str] = []
            if s.charts:
                features.append(f"{len(s.charts)} chart")
            if s.tables:
                features.append(f"{len(s.tables)} tabel")
            if s.bullets:
                features.append(f"{len(s.bullets)} poin")
            previews.append(
                SheetPreview(
                    name=f"Slide {s.slide_number}: {s.title[:28]}",
                    rows=len(s.bullets),
                    columns=len(s.charts) + len(s.tables),
                    column_names=features,
                    numeric_columns=[],
                    category_columns=[],
                )
            )
        return previews

    def to_ai_dossier(self) -> dict[str, Any]:
        return {
            "source_type": "pptx_redesign",
            "filename": self.filename,
            "total_original_slides": len(self.slides),
            "slides": [
                {
                    "slide_number": s.slide_number,
                    "title": s.title,
                    "subtitle": s.subtitle,
                    "bullets": s.bullets,
                    "charts": [c.model_dump() for c in s.charts],
                    "tables": [t.model_dump() for t in s.tables],
                    "speaker_notes": s.speaker_notes,
                }
                for s in self.slides
            ],
        }


def _extract_chart(shape) -> ChartSpec | None:
    try:
        chart = shape.chart
        title = ""
        if chart.has_title and chart.chart_title.has_text_frame:
            title = chart.chart_title.text_frame.text.strip()

        plot = chart.plots[0]
        categories = [str(c.label) for c in plot.categories]
        if not categories:
            return None

        series_list: list[ChartSeries] = []
        for s in chart.series:
            vals: list[float] = []
            for v in s.values:
                try:
                    vals.append(round(float(v), 2) if v is not None else 0.0)
                except (TypeError, ValueError):
                    vals.append(0.0)
            if vals:
                series_list.append(ChartSeries(name=str(s.name or "Series"), values=vals[: len(categories)]))

        if not series_list:
            return None

        return ChartSpec(
            title=title or "Grafik Data",
            chart_type=_map_xl_chart_type(chart.chart_type),
            categories=categories,
            series=series_list,
        )
    except Exception:
        return None


def _extract_table(shape) -> TableSpec | None:
    try:
        tbl = shape.table
        if len(tbl.rows) < 2 or len(tbl.columns) < 1:
            return None
        headers = [cell.text.strip() for cell in tbl.rows[0].cells]
        rows: list[list[str]] = []
        for r_idx in range(1, min(len(tbl.rows), 12)):
            row_vals = [cell.text.strip() for cell in tbl.rows[r_idx].cells]
            if any(row_vals):
                rows.append(row_vals)
        if not any(headers) and not rows:
            return None
        return TableSpec(headers=headers, rows=rows)
    except Exception:
        return None


def _clean_text(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def parse_pptx_bytes(file_bytes: bytes, filename: str) -> ParsedPresentation:
    prs = Presentation(io.BytesIO(file_bytes))
    extracted: list[ExtractedSlide] = []

    for idx, slide in enumerate(prs.slides, start=1):
        title = ""
        subtitle = ""
        bullets: list[str] = []
        charts: list[ChartSpec] = []
        tables: list[TableSpec] = []

        # Try standard title placeholder first
        if slide.shapes.title and slide.shapes.title.has_text_frame:
            title = _clean_text(slide.shapes.title.text_frame.text)

        text_blocks: list[tuple[float, str, list[str]]] = []

        for shape in slide.shapes:
            if shape.has_chart:
                c = _extract_chart(shape)
                if c:
                    charts.append(c)
                continue

            if shape.has_table:
                t = _extract_table(shape)
                if t:
                    tables.append(t)
                continue

            if shape.has_text_frame:
                if slide.shapes.title is not None and shape == slide.shapes.title:
                    continue
                paras = [_clean_text(p.text) for p in shape.text_frame.paragraphs]
                paras = [p for p in paras if p]
                if not paras:
                    continue
                # Ignore tiny footer page numbers like "1 / 9" or single digits
                if len(paras) == 1 and re.match(r"^\d+(\s*/\s*\d+)?$", paras[0]):
                    continue
                top_pos = float(shape.top or 0)
                text_blocks.append((top_pos, paras[0], paras))

        # Sort text blocks top-to-bottom
        text_blocks.sort(key=lambda item: item[0])

        for _, first_line, paras in text_blocks:
            if not title and len(first_line) <= 110:
                title = first_line
                if len(paras) > 1:
                    bullets.extend(paras[1:])
            elif not subtitle and len(paras) == 1 and len(first_line) <= 130 and not bullets:
                subtitle = first_line
            else:
                for p in paras:
                    # Skip common decorative headers from previous decks
                    if p.upper() in ("KEY INSIGHTS", "EXECUTIVE TAKEAWAYS"):
                        continue
                    cleaned = re.sub(r"^[\u2022\u25aa\-\*\d]+\s*[\.\)]?\s*", "", p).strip()
                    if cleaned and cleaned != title and cleaned != subtitle:
                        bullets.append(cleaned)

        if not title:
            title = f"Slide {idx}"

        notes = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes = _clean_text(slide.notes_slide.notes_text_frame.text)
        except Exception:
            pass

        extracted.append(
            ExtractedSlide(
                slide_number=idx,
                title=title,
                subtitle=subtitle,
                bullets=bullets[:10],
                charts=charts,
                tables=tables,
                speaker_notes=notes,
            )
        )

    if not extracted:
        raise ValueError("File PowerPoint tidak memiliki slide yang dapat dibaca.")

    return ParsedPresentation(filename=filename, slides=extracted)
