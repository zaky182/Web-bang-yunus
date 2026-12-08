from typing import Literal, Optional
from pydantic import BaseModel, Field


SlideLayoutType = Literal[
    "cover",
    "executive_dashboard",
    "table_two_charts",
    "kpi_table_charts",
    "kpi_summary",
    "chart_insight",
    "two_charts",
    "table_summary",
    "recommendations",
    "closing",
]

ChartType = Literal[
    "column",
    "bar",
    "line",
    "area",
    "pie",
    "doughnut",
    "stacked_column",
]


class KpiItem(BaseModel):
    label: str
    value: str
    delta: Optional[str] = None
    note: Optional[str] = None


class ChartSeries(BaseModel):
    name: str
    values: list[float]


class ChartSpec(BaseModel):
    title: str
    subtitle: Optional[str] = None
    chart_type: ChartType = "column"
    categories: list[str]
    series: list[ChartSeries]
    unit: Optional[str] = None
    source_sheet: Optional[str] = None


class TableSpec(BaseModel):
    headers: list[str]
    rows: list[list[str]]


class SlideSpec(BaseModel):
    id: str
    layout: SlideLayoutType
    title: str
    subtitle: Optional[str] = None
    section_label: Optional[str] = None
    bullets: list[str] = Field(default_factory=list)
    kpis: list[KpiItem] = Field(default_factory=list)
    chart: Optional[ChartSpec] = None
    secondary_chart: Optional[ChartSpec] = None
    table: Optional[TableSpec] = None
    speaker_notes: Optional[str] = None


class DeckOutline(BaseModel):
    deck_title: str
    deck_subtitle: Optional[str] = None
    language: str = "id"
    executive_summary: str
    slides: list[SlideSpec]


class SheetPreview(BaseModel):
    name: str
    rows: int
    columns: int
    column_names: list[str]
    numeric_columns: list[str]
    category_columns: list[str]


class AnalyzeResponse(BaseModel):
    session_id: str
    filename: str
    source_type: Literal["excel", "pptx"] = "excel"
    ai_mode: Literal["gemini", "smart_local"]
    ai_model: Optional[str] = None
    sheets: list[SheetPreview]
    outline: DeckOutline
    assistant_message: str


class ReviseRequest(BaseModel):
    session_id: str
    instruction: str
    current_outline: DeckOutline


class ReviseResponse(BaseModel):
    outline: DeckOutline
    assistant_message: str
    ai_mode: Literal["gemini", "smart_local"]


class ExportRequest(BaseModel):
    session_id: Optional[str] = None
    outline: DeckOutline
    theme_id: str = "executive_navy"
    accent_color: Optional[str] = None
    logo_base64: Optional[str] = None
    company_name: Optional[str] = None
