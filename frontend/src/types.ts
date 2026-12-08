export type SlideLayoutType =
  | "cover"
  | "executive_dashboard"
  | "table_two_charts"
  | "kpi_table_charts"
  | "kpi_summary"
  | "chart_insight"
  | "two_charts"
  | "table_summary"
  | "recommendations"
  | "closing";

export type ChartType =
  | "column"
  | "bar"
  | "line"
  | "area"
  | "pie"
  | "doughnut"
  | "stacked_column";

export interface KpiItem {
  label: string;
  value: string;
  delta?: string | null;
  note?: string | null;
}

export interface ChartSeries {
  name: string;
  values: number[];
}

export interface ChartSpec {
  title: string;
  subtitle?: string | null;
  chart_type: ChartType;
  categories: string[];
  series: ChartSeries[];
  unit?: string | null;
  source_sheet?: string | null;
}

export interface TableSpec {
  headers: string[];
  rows: string[][];
}

export interface SlideSpec {
  id: string;
  layout: SlideLayoutType;
  title: string;
  subtitle?: string | null;
  section_label?: string | null;
  bullets: string[];
  kpis: KpiItem[];
  chart?: ChartSpec | null;
  secondary_chart?: ChartSpec | null;
  table?: TableSpec | null;
  speaker_notes?: string | null;
}

export interface DeckOutline {
  deck_title: string;
  deck_subtitle?: string | null;
  language: string;
  executive_summary: string;
  slides: SlideSpec[];
}

export interface SheetPreview {
  name: string;
  rows: number;
  columns: number;
  column_names: string[];
  numeric_columns: string[];
  category_columns: string[];
}

export interface ThemeSpec {
  id: string;
  name: string;
  description: string;
  is_dark: boolean;
  bg: string;
  surface: string;
  primary: string;
  accent: string;
  text: string;
  text_muted: string;
  border: string;
  cover_bg: string;
  cover_text: string;
  chart_palette: string[];
}

export interface AiModelOption {
  id: string;
  name: string;
  description: string;
}

export interface HealthResponse {
  status: string;
  gemini_configured: boolean;
  gemini_model: string | null;
  api_key_masked?: string | null;
  available_models?: AiModelOption[];
  themes: ThemeSpec[];
}

export type SourceMode = "excel" | "pptx";

export interface AnalyzeResponse {
  session_id: string;
  filename: string;
  source_type: SourceMode;
  ai_mode: "gemini" | "smart_local";
  ai_model: string | null;
  sheets: SheetPreview[];
  outline: DeckOutline;
  assistant_message: string;
}

export interface ReviseResponse {
  outline: DeckOutline;
  assistant_message: string;
  ai_mode: "gemini" | "smart_local";
}

export interface ChatMessage {
  role: "user" | "assistant";
  content: string;
}

export interface ProSlideSummary {
  slide_number: number;
  title: string;
  subtitle: string;
  bullets: string[];
  chart_count: number;
  table_count: number;
  chart_types: string[];
}

export interface ProGenerateResponse {
  session_id: string;
  filename: string;
  source_type: SourceMode;
  deck_title: string;
  model_used: string;
  slides: ProSlideSummary[];
  assistant_message: string;
}
