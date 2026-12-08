from __future__ import annotations

import io
import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Any

import openpyxl
import pandas as pd

from models import ChartSeries, ChartSpec, SheetPreview


TOTAL_ROW_PATTERN = re.compile(r"^(total|grand\s*total|subtotal|jumlah|keseluruhan|rata-rata|average)\b", re.I)
DATE_COL_HINTS = ("bulan", "month", "tanggal", "date", "periode", "period", "kuartal", "quarter", "tahun", "year", "minggu", "week")


@dataclass
class ParsedSheet:
    name: str
    title_banner: str
    df: pd.DataFrame
    numeric_cols: list[str]
    category_cols: list[str]
    date_cols: list[str]
    kpis: list[dict[str, Any]] = field(default_factory=list)
    chart_candidates: list[dict[str, Any]] = field(default_factory=list)
    top_table: dict[str, Any] = field(default_factory=dict)


@dataclass
class ParsedWorkbook:
    filename: str
    sheets: list[ParsedSheet]

    def to_previews(self) -> list[SheetPreview]:
        return [
            SheetPreview(
                name=s.name,
                rows=int(len(s.df)),
                columns=int(len(s.df.columns)),
                column_names=[str(c) for c in s.df.columns],
                numeric_columns=s.numeric_cols,
                category_columns=s.category_cols,
            )
            for s in self.sheets
        ]

    def to_ai_dossier(self) -> dict[str, Any]:
        """Compact, 100% deterministic numerical summary sent to Gemini."""
        dossier_sheets = []
        for s in self.sheets:
            sample_rows = []
            for _, row in s.df.head(8).iterrows():
                sample_rows.append({str(k): _format_cell(v) for k, v in row.items()})

            dossier_sheets.append(
                {
                    "sheet_name": s.name,
                    "title_banner": s.title_banner,
                    "row_count": int(len(s.df)),
                    "columns": [str(c) for c in s.df.columns],
                    "numeric_columns": s.numeric_cols,
                    "category_columns": s.category_cols,
                    "date_columns": s.date_cols,
                    "verified_kpis": s.kpis,
                    "verified_chart_datasets": s.chart_candidates,
                    "summary_table": s.top_table,
                    "sample_rows": sample_rows,
                }
            )
        return {
            "filename": self.filename,
            "total_sheets": len(self.sheets),
            "sheets": dossier_sheets,
        }


def _clean_number(val: Any) -> float | None:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        if math.isnan(val) or math.isinf(val):
            return None
        return float(val)
    if isinstance(val, str):
        s = val.strip()
        if not s or s in ("-", "--", "N/A", "n/a", "#N/A", "#DIV/0!", "#VALUE!"):
            return None
        is_pct = s.endswith("%")
        s = re.sub(r"^(rp\.?|idr|usd|\$|€|£)\s*", "", s, flags=re.I)
        s = s.replace("%", "").strip()
        # Handle parentheses for negative numbers e.g. (1,200)
        neg = False
        if s.startswith("(") and s.endswith(")"):
            neg = True
            s = s[1:-1].strip()
        # Distinguish Indonesian 1.250.000,50 vs US 1,250,000.50
        if re.match(r"^-?\d{1,3}(\.\d{3})+(,\d+)?$", s):
            s = s.replace(".", "").replace(",", ".")
        elif re.match(r"^-?\d{1,3}(,\d{3})+(\.\d+)?$", s):
            s = s.replace(",", "")
        elif "," in s and "." not in s and len(s.split(",")[1]) <= 2:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
        try:
            num = float(s)
            if neg:
                num = -num
            return num
        except ValueError:
            return None
    return None


def _format_cell(val: Any) -> str:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return ""
    if isinstance(val, (datetime, date)):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, float):
        if abs(val) >= 1_000_000_000:
            return f"{val / 1_000_000_000:.2f}B"
        if abs(val) >= 1_000_000:
            return f"{val / 1_000_000:.2f}M"
        if val.is_integer():
            return f"{int(val):,}"
        return f"{val:,.2f}"
    if isinstance(val, int):
        return f"{val:,}"
    return str(val).strip()


def format_compact_number(val: float) -> str:
    abs_v = abs(val)
    if abs_v >= 1_000_000_000:
        return f"{val / 1_000_000_000:,.2f}B"
    if abs_v >= 1_000_000:
        return f"{val / 1_000_000:,.2f}M"
    if abs_v >= 10_000:
        return f"{val / 1_000:,.1f}K"
    if float(val).is_integer():
        return f"{int(val):,}"
    return f"{val:,.2f}"


def _extract_matrix(ws: openpyxl.worksheet.worksheet.Worksheet) -> list[list[Any]]:
    max_row = min(ws.max_row or 0, 5000)
    max_col = min(ws.max_column or 0, 60)
    if max_row == 0 or max_col == 0:
        return []

    matrix: list[list[Any]] = [
        [ws.cell(r, c).value for c in range(1, max_col + 1)]
        for r in range(1, max_row + 1)
    ]

    # Propagate merged cell values into top row / full range for headers
    for merged in ws.merged_cells.ranges:
        min_c, min_r, max_c, max_r = merged.bounds
        if min_r > max_row or min_c > max_col:
            continue
        top_val = matrix[min_r - 1][min_c - 1]
        for r in range(min_r, min(max_r, max_row) + 1):
            for c in range(min_c, min(max_c, max_col) + 1):
                if matrix[r - 1][c - 1] is None:
                    matrix[r - 1][c - 1] = top_val

    return matrix


def _detect_header_row(matrix: list[list[Any]]) -> tuple[int, str]:
    """Find the most likely table header row within the first 20 rows."""
    scan_limit = min(len(matrix), 20)
    best_idx = 0
    best_score = -1.0

    for idx in range(scan_limit):
        row = matrix[idx]
        non_empty = [v for v in row if v is not None and str(v).strip() != ""]
        if len(non_empty) < 2:
            continue
        str_count = sum(1 for v in non_empty if isinstance(v, str) and _clean_number(v) is None)
        unique_count = len({str(v).strip().lower() for v in non_empty})

        # Look at next row to verify it contains data (numbers or diverse values)
        next_data_bonus = 0.0
        if idx + 1 < len(matrix):
            next_row = matrix[idx + 1]
            next_non_empty = [v for v in next_row if v is not None and str(v).strip() != ""]
            next_nums = sum(1 for v in next_non_empty if _clean_number(v) is not None)
            if len(next_non_empty) >= max(2, len(non_empty) - 1):
                next_data_bonus += 3.0
            if next_nums >= 1:
                next_data_bonus += 2.5

        score = (len(non_empty) * 1.5) + (str_count * 1.2) + (unique_count * 0.8) + next_data_bonus
        if score > best_score:
            best_score = score
            best_idx = idx

    # Collect any title/banner lines above the header row
    banner_parts: list[str] = []
    for idx in range(best_idx):
        vals = [str(v).strip() for v in matrix[idx] if v is not None and str(v).strip()]
        deduped = list(dict.fromkeys(vals))
        if deduped:
            banner_parts.append(" - ".join(deduped[:3]))
    title_banner = " | ".join(banner_parts[:2])
    return best_idx, title_banner


def _build_dataframe(matrix: list[list[Any]], header_idx: int) -> pd.DataFrame:
    raw_headers = matrix[header_idx]
    data_rows = matrix[header_idx + 1 :]

    # Keep only columns that have a header or at least one data value
    keep_col_indices: list[int] = []
    for c in range(len(raw_headers)):
        has_header = raw_headers[c] is not None and str(raw_headers[c]).strip() != ""
        has_data = any(
            c < len(r) and r[c] is not None and str(r[c]).strip() != ""
            for r in data_rows[:200]
        )
        if has_header or has_data:
            keep_col_indices.append(c)

    if not keep_col_indices:
        return pd.DataFrame()

    # Deduplicate column names cleanly
    seen: dict[str, int] = {}
    columns: list[str] = []
    for i, c in enumerate(keep_col_indices):
        raw_name = str(raw_headers[c]).strip() if raw_headers[c] is not None else ""
        if not raw_name:
            raw_name = f"Kolom_{i + 1}"
        raw_name = re.sub(r"\s+", " ", raw_name)
        count = seen.get(raw_name, 0)
        seen[raw_name] = count + 1
        columns.append(raw_name if count == 0 else f"{raw_name}_{count + 1}")

    cleaned_rows: list[list[Any]] = []
    for r in data_rows:
        row_vals = [r[c] if c < len(r) else None for c in keep_col_indices]
        if all(v is None or str(v).strip() == "" for v in row_vals):
            continue
        first_non_empty = next((str(v).strip() for v in row_vals if v is not None and str(v).strip()), "")
        if TOTAL_ROW_PATTERN.match(first_non_empty):
            continue
        cleaned_rows.append(row_vals)

    if not cleaned_rows:
        return pd.DataFrame(columns=columns)

    return pd.DataFrame(cleaned_rows, columns=columns)


def _analyze_sheet(name: str, title_banner: str, df: pd.DataFrame) -> ParsedSheet:
    numeric_cols: list[str] = []
    category_cols: list[str] = []
    date_cols: list[str] = []

    work_df = df.copy()

    for col in work_df.columns:
        col_str = str(col)
        col_lower = col_str.lower()
        series = work_df[col]
        non_null = series.dropna()
        if len(non_null) == 0:
            continue

        # Check date column
        is_date_obj = sum(1 for v in non_null if isinstance(v, (datetime, date))) >= len(non_null) * 0.7
        if is_date_obj:
            work_df[col] = series.apply(
                lambda v: v.strftime("%Y-%m") if isinstance(v, (datetime, date)) else str(v)
            )
            date_cols.append(col_str)
            category_cols.append(col_str)
            continue

        # Check numeric column
        parsed_nums = [_clean_number(v) for v in non_null]
        valid_num_ratio = sum(1 for v in parsed_nums if v is not None) / max(len(non_null), 1)
        is_year_like = col_lower in ("tahun", "year") and all(
            v is not None and 1990 <= v <= 2100 and float(v).is_integer() for v in parsed_nums if v is not None
        )

        if valid_num_ratio >= 0.7 and not is_year_like:
            work_df[col] = series.apply(_clean_number)
            numeric_cols.append(col_str)
        else:
            work_df[col] = series.apply(lambda v: str(v).strip() if v is not None else "")
            if any(h in col_lower for h in DATE_COL_HINTS):
                date_cols.append(col_str)
            category_cols.append(col_str)

    # Compute verified KPIs
    kpis: list[dict[str, Any]] = []
    for ncol in numeric_cols[:6]:
        vals = work_df[ncol].dropna()
        if len(vals) == 0:
            continue
        total_val = float(vals.sum())
        avg_val = float(vals.mean())
        max_val = float(vals.max())
        min_val = float(vals.min())
        is_rate_like = any(k in ncol.lower() for k in ("%", "persen", "margin", "rate", "rasio", "growth", "skor", "score", "rata"))
        kpis.append(
            {
                "column": ncol,
                "sum": round(total_val, 2),
                "sum_formatted": format_compact_number(total_val),
                "average": round(avg_val, 2),
                "average_formatted": format_compact_number(avg_val),
                "min": round(min_val, 2),
                "max": round(max_val, 2),
                "prefer_average": is_rate_like,
            }
        )

    # Build deterministic chart candidates
    chart_candidates: list[dict[str, Any]] = []
    primary_nums = numeric_cols[:3]

    # 1. Time / trend chart if date_cols exist
    for dcol in date_cols[:1]:
        if not primary_nums:
            break
        grouped = (
            work_df.groupby(dcol, sort=False)[primary_nums[:2]]
            .sum(numeric_only=True)
            .reset_index()
        )
        grouped = grouped[grouped[dcol].astype(str).str.strip() != ""].head(14)
        if len(grouped) >= 2:
            chart_candidates.append(
                {
                    "dataset_id": f"{name}__trend__{dcol}",
                    "suggested_chart_type": "line" if len(grouped) >= 5 else "column",
                    "title": f"Tren {', '.join(primary_nums[:2])} per {dcol}",
                    "categories": [str(x) for x in grouped[dcol].tolist()],
                    "series": [
                        {
                            "name": ncol,
                            "values": [round(float(v), 2) for v in grouped[ncol].fillna(0).tolist()],
                        }
                        for ncol in primary_nums[:2]
                    ],
                    "source_sheet": name,
                }
            )

    # 2. Category breakdown charts
    non_date_cats = [c for c in category_cols if c not in date_cols]
    for ccol in non_date_cats[:2]:
        if not primary_nums:
            break
        unique_n = work_df[ccol].nunique(dropna=True)
        if unique_n < 2 or unique_n > 60:
            continue
        sort_col = primary_nums[0]
        grouped = (
            work_df.groupby(ccol, sort=False)[primary_nums[:2]]
            .sum(numeric_only=True)
            .sort_values(by=sort_col, ascending=False)
            .reset_index()
        )
        grouped = grouped[grouped[ccol].astype(str).str.strip() != ""].head(10)
        if len(grouped) >= 2:
            if len(grouped) <= 5 and len(primary_nums) == 1:
                ctype = "doughnut"
            elif len(grouped) > 6:
                ctype = "bar"
            else:
                ctype = "column"

            chart_candidates.append(
                {
                    "dataset_id": f"{name}__cat__{ccol}",
                    "suggested_chart_type": ctype,
                    "title": f"{sort_col} berdasarkan {ccol}",
                    "categories": [str(x) for x in grouped[ccol].tolist()],
                    "series": [
                        {
                            "name": ncol,
                            "values": [round(float(v), 2) for v in grouped[ncol].fillna(0).tolist()],
                        }
                        for ncol in primary_nums[:2]
                    ],
                    "source_sheet": name,
                }
            )

            # Also add single-series proportion candidate if <= 6 categories
            if 2 <= len(grouped) <= 6 and len(primary_nums) >= 2:
                chart_candidates.append(
                    {
                        "dataset_id": f"{name}__share__{ccol}",
                        "suggested_chart_type": "doughnut",
                        "title": f"Proporsi {sort_col} per {ccol}",
                        "categories": [str(x) for x in grouped[ccol].tolist()],
                        "series": [
                            {
                                "name": sort_col,
                                "values": [round(float(v), 2) for v in grouped[sort_col].fillna(0).tolist()],
                            }
                        ],
                        "source_sheet": name,
                    }
                )

    # Build compact summary table (top 8 rows, max 6 columns)
    display_cols = (category_cols[:2] + numeric_cols[:4])[:6]
    if not display_cols:
        display_cols = list(work_df.columns[:6])
    table_df = work_df[display_cols].head(8)
    top_table = {
        "headers": [str(c) for c in display_cols],
        "rows": [[_format_cell(v) for v in row] for row in table_df.values.tolist()],
    }

    return ParsedSheet(
        name=name,
        title_banner=title_banner,
        df=work_df,
        numeric_cols=numeric_cols,
        category_cols=category_cols,
        date_cols=date_cols,
        kpis=kpis,
        chart_candidates=chart_candidates,
        top_table=top_table,
    )


def parse_excel_bytes(file_bytes: bytes, filename: str) -> ParsedWorkbook:
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    parsed_sheets: list[ParsedSheet] = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        if ws.sheet_state == "hidden":
            continue
        matrix = _extract_matrix(ws)
        if not matrix:
            continue
        header_idx, title_banner = _detect_header_row(matrix)
        df = _build_dataframe(matrix, header_idx)
        if df.empty or len(df.columns) == 0:
            continue
        parsed_sheets.append(_analyze_sheet(sheet_name, title_banner, df))

    if not parsed_sheets:
        raise ValueError("Tidak ditemukan tabel data yang valid di dalam file Excel ini.")

    return ParsedWorkbook(filename=filename, sheets=parsed_sheets)
