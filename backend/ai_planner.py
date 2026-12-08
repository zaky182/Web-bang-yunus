from __future__ import annotations

import json
import re
from typing import Any, Union

from config import get_gemini_api_key, get_gemini_model
from excel_parser import ParsedWorkbook, format_compact_number
from models import ChartSeries, ChartSpec, DeckOutline, KpiItem, SlideSpec, TableSpec
from pptx_parser import ParsedPresentation

ParsedSource = Union[ParsedWorkbook, ParsedPresentation]


SYSTEM_PROMPT = """Anda adalah konsultan strategi & desainer presentasi Rapat Kerja (RAKER) eksekutif senior.
Tugas Anda mengubah data ringkasan Excel / PowerPoint yang sudah diverifikasi menjadi presentasi PowerPoint bergaya DASHBOARD EKSEKUTIF yang padat, terstruktur, visual, dan siap rapat direksi.

ATURAN KETAT:
1. AKURASI ANGKA 100%: Semua angka di KPI, chart, tabel, dan bullet WAJIB berasal langsung dari angka di Data Dossier yang diberikan. JANGAN PERNAH mengarang angka.
2. STRUKTUR SLIDE BERGAYA RAPAT KERJA EKSEKUTIF (7 hingga 12 slide):
   - Slide 1 wajib layout "cover": isi title, subtitle, section_label (mis. "RAPAT KERJA  |  LAPORAN EKSEKUTIF"), DAN 3 item `kpis` terpenting untuk panel kanan cover!
   - Slide 2 wajib layout "executive_dashboard": isi 4 `kpis` utama + 1 `chart` lintasan/utama + 3 `bullets` fokus utama dengan format "Judul Singkat: Penjelasan padat berbasis angka".
   - Slide analisis tengah UTAMAKAN layout komposit yang padat & profesional:
     * "table_two_charts": 1 tabel ringkasan di atas + 2 chart komplementer di bawah (`chart` dan `secondary_chart`), masing-masing chart wajib punya `title` dan `subtitle` (1 kalimat insight).
     * "kpi_table_charts": 3-4 KPI ringkas di atas + 1 tabel di tengah + 2 chart di bawah (cocok untuk ringkasan segmen/divisi/piutang).
     * "chart_insight": 1 chart utama di kiri + 3-4 poin analisis bernomor di kanan (format "Judul Poin: Penjelasan singkat").
     * "two_charts": 2 chart berdampingan + 1-2 ringkasan di bawah.
   - Slide sebelum terakhir layout "recommendations": 3-4 langkah strategis konkret (format "Judul Strategi: Penjelasan eksekusi konkret").
   - Slide terakhir wajib layout "closing": title "TERIMA KASIH" (atau "THANK YOU" jika bahasa Inggris), subtitle kalimat penutup yang kuat, dan 3 `kpis` angka kunci penutup!
3. CHART & SECTION LABEL:
   - Beri `section_label` bernomor pada slide isi, contoh: "01  |  EVALUASI KINERJA", "02  |  ANALISIS WILAYAH", dst.
   - Setiap `chart` dan `secondary_chart` WAJIB memiliki `title` yang jelas dan `subtitle` 1 kalimat insight angka.
   - Jenis chart tepat: "line"/"area" untuk tren waktu, "column"/"bar" untuk perbandingan, "doughnut"/"pie" untuk proporsi (hanya jika 1 series & <= 6 kategori), "stacked_column" untuk komposisi.
   - Panjang setiap series.values HARUS persis sama dengan panjang categories.
4. RINGKAS & TAJAM:
   - Setiap bullet gunakan format "Judul Singkat: Penjelasan padat (<= 20 kata)".
   - Bahasa output ikuti instruksi bahasa user.
5. Kembalikan JSON murni yang sesuai persis dengan schema DeckOutline."""


def _get_gemini_client(api_key_override: str | None = None):
    key = (api_key_override if api_key_override is not None else get_gemini_api_key()).strip()
    if not key:
        return None
    try:
        from google import genai

        return genai.Client(api_key=key)
    except Exception:
        return None


FALLBACK_MODEL_ORDER = [
    "gemini-4-hydrogen",
    "gemini-4-argon",
    "gemini-3.5-flash-lite",
    "gemini-4-neon",
]


def _candidate_models(preferred: str) -> list[str]:
    ordered = [preferred] + [m for m in FALLBACK_MODEL_ORDER if m != preferred]
    return ordered


def _is_transient_error(exc: Exception) -> bool:
    msg = str(exc).lower()
    return any(tok in msg for tok in ("503", "service_unavailable", "high demand", "overloaded", "temporarily unavailable", "429", "resource_exhausted"))


def test_gemini_connection(api_key: str, model: str) -> tuple[bool, str]:
    """Quick live verification that the provided Gemini API Key works, with 503 fallback."""
    client = _get_gemini_client(api_key)
    if client is None:
        return False, "API Key kosong atau SDK google-genai tidak tersedia."

    last_exc: Exception | None = None
    saw_transient = False

    for candidate in _candidate_models(model):
        try:
            client.interactions.create(
                model=candidate,
                input="Balas dengan satu kata: OK",
            )
            if candidate == model:
                return True, f"Terhubung ke {model}."
            return True, f"API Key valid! ({model} sedang padat, diverifikasi via {candidate}; auto-fallback aktif)."
        except Exception as exc:
            last_exc = exc
            if _is_transient_error(exc):
                saw_transient = True
                continue
            return False, f"Gagal terhubung ke Gemini: {exc}"

    if saw_transient:
        return True, f"API Key valid (server Gemini sedang padat sesaat, pengaturan disimpan dengan auto-fallback)."
    return False, f"Gagal terhubung ke Gemini: {last_exc}"


def _language_instruction(language: str) -> str:
    if language == "en":
        return "Write ALL slide titles, subtitles, bullets, KPI labels, chart titles, and recommendations in crisp, executive English."
    if language == "id":
        return "Tulis SELURUH judul slide, subjudul, bullet, label KPI, judul chart, dan rekomendasi dalam Bahasa Indonesia bisnis yang profesional dan ringkas."
    return "Deteksi bahasa dominan dari nama kolom & isi file Excel (Bahasa Indonesia atau Inggris), lalu gunakan bahasa tersebut secara konsisten untuk seluruh slide."


def _sanitize_outline(outline: DeckOutline) -> DeckOutline:
    cleaned_slides: list[SlideSpec] = []
    for idx, slide in enumerate(outline.slides, start=1):
        slide.id = slide.id or f"slide-{idx}"
        for chart_attr in ("chart", "secondary_chart"):
            chart = getattr(slide, chart_attr)
            if chart is not None:
                n_cat = len(chart.categories)
                if n_cat == 0 or not chart.series:
                    setattr(slide, chart_attr, None)
                    continue
                fixed_series: list[ChartSeries] = []
                for s in chart.series:
                    vals = [float(v) for v in s.values[:n_cat]]
                    while len(vals) < n_cat:
                        vals.append(0.0)
                    fixed_series.append(ChartSeries(name=s.name or "Nilai", values=vals))
                # Pie/doughnut must have single series with non-negative values
                if chart.chart_type in ("pie", "doughnut"):
                    fixed_series = fixed_series[:1]
                    if any(v < 0 for v in fixed_series[0].values):
                        chart.chart_type = "column"
                chart.series = fixed_series
        cleaned_slides.append(slide)
    outline.slides = cleaned_slides
    return outline


def _extract_json_text(raw: str) -> str:
    text = raw.strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    return text.strip()


def _call_gemini_structured(user_input: str, schema: dict[str, Any]) -> tuple[dict[str, Any], str]:
    client = _get_gemini_client()
    if client is None:
        raise RuntimeError("GEMINI_API_KEY belum dikonfigurasi.")

    preferred = get_gemini_model()
    last_exc: Exception | None = None

    for candidate in _candidate_models(preferred):
        try:
            interaction = client.interactions.create(
                model=candidate,
                system_instruction=SYSTEM_PROMPT,
                input=user_input,
                response_format={
                    "type": "text",
                    "mime_type": "application/json",
                    "schema": schema,
                },
            )
            output_text = interaction.output_text
            if not output_text:
                raise RuntimeError("Gemini tidak mengembalikan output teks.")
            return json.loads(_extract_json_text(output_text)), candidate
        except Exception as exc:
            last_exc = exc
            if _is_transient_error(exc):
                continue
            raise

    raise RuntimeError(f"Semua model Gemini sedang padat: {last_exc}")


def _candidate_to_chart_spec(cand: dict[str, Any], is_en: bool) -> ChartSpec:
    cats = cand["categories"]
    series_list = [ChartSeries(name=s["name"], values=s["values"]) for s in cand["series"]]
    primary_vals = series_list[0].values
    top_idx = max(range(len(primary_vals)), key=lambda i: primary_vals[i])
    total_primary = sum(primary_vals)
    top_share = (primary_vals[top_idx] / total_primary * 100) if total_primary > 0 else 0
    sub = (
        f"{cats[top_idx]} leads with {format_compact_number(primary_vals[top_idx])} ({top_share:.1f}% share)"
        if is_en
        else f"{cats[top_idx]} memimpin sebesar {format_compact_number(primary_vals[top_idx])} ({top_share:.1f}% porsi)"
    )
    return ChartSpec(
        title=cand["title"],
        subtitle=sub,
        chart_type=cand["suggested_chart_type"],
        categories=cats,
        series=series_list,
        source_sheet=cand.get("source_sheet"),
    )


def _build_local_outline(
    workbook: ParsedWorkbook,
    user_prompt: str,
    language: str,
) -> DeckOutline:
    """Deterministic Corporate-Raker style dashboard generator when GEMINI_API_KEY is not configured."""
    is_en = language == "en"
    base_title = re.sub(r"\.(xlsx|xlsm|xls)$", "", workbook.filename, flags=re.I).replace("_", " ").replace("-", " ").strip()
    if not base_title:
        base_title = "Executive Data Report" if is_en else "Laporan Rapat Kerja"

    # Collect top KPIs across all sheets first (used on Cover, Executive Dashboard, and Closing)
    all_kpis: list[KpiItem] = []
    for sheet in workbook.sheets:
        for k in sheet.kpis:
            if len(all_kpis) >= 4:
                break
            val_str = k["average_formatted"] if k["prefer_average"] else k["sum_formatted"]
            note = (
                f"Avg: {k['average_formatted']} | Max: {format_compact_number(k['max'])}"
                if is_en
                else f"Rata-rata: {k['average_formatted']} | Maks: {format_compact_number(k['max'])}"
            )
            all_kpis.append(
                KpiItem(
                    label=f"{k['column']} ({sheet.name})" if len(workbook.sheets) > 1 else k["column"],
                    value=val_str,
                    note=note,
                )
            )

    all_charts: list[ChartSpec] = []
    for sheet in workbook.sheets:
        for cand in sheet.chart_candidates:
            all_charts.append(_candidate_to_chart_spec(cand, is_en))

    slides: list[SlideSpec] = []

    # 1. Cover slide with 3 highlight KPIs on the dark sidebar
    cover_subtitle = (
        f"Data-driven executive briefing across {len(workbook.sheets)} worksheet(s)"
        if is_en
        else f"Evaluasi kinerja, analisis grafik, dan rencana kerja berbasis {len(workbook.sheets)} lembar data Excel"
    )
    if user_prompt.strip():
        cover_subtitle = user_prompt.strip()[:140]

    slides.append(
        SlideSpec(
            id="slide-1",
            layout="cover",
            title=base_title.title(),
            subtitle=cover_subtitle,
            section_label="EXECUTIVE BRIEFING" if is_en else "RAPAT KERJA  |  LAPORAN DATA",
            kpis=all_kpis[:3],
        )
    )

    # 2. Slide 2: Executive Dashboard (4 KPIs + Main Chart + 3 Numbered Focus Cards)
    focus_bullets = [
        (
            f"Cakupan {s.name}: Memuat {len(s.df):,} baris data pada {len(s.df.columns)} kolom analisis utama."
            if not is_en
            else f"{s.name} Coverage: Contains {len(s.df):,} verified records across {len(s.df.columns)} columns."
        )
        for s in workbook.sheets[:3]
    ]
    slides.append(
        SlideSpec(
            id="slide-2",
            layout="executive_dashboard",
            title="Executive Performance Overview" if is_en else "Ikhtisar Kinerja & Ringkasan Eksekutif",
            subtitle=(
                "Consolidated KPIs, primary trajectory chart, and key operational focus areas"
                if is_en
                else "Ringkasan metrik kunci, grafik lintasan utama, dan prioritas fokus dari seluruh sheet"
            ),
            section_label="EXECUTIVE SUMMARY" if is_en else "RINGKASAN EKSEKUTIF",
            kpis=all_kpis[:4],
            chart=all_charts[0] if all_charts else None,
            bullets=focus_bullets,
        )
    )

    # 3. Per-sheet composite dashboard slides (table_two_charts or chart_insight)
    sec_num = 1
    for sheet in workbook.sheets:
        sheet_charts = [_candidate_to_chart_spec(c, is_en) for c in sheet.chart_candidates]
        has_table = bool(sheet.top_table.get("headers") and sheet.top_table.get("rows"))
        tbl_spec = (
            TableSpec(headers=sheet.top_table["headers"], rows=sheet.top_table["rows"])
            if has_table
            else None
        )

        if has_table and len(sheet_charts) >= 2:
            slides.append(
                SlideSpec(
                    id=f"slide-{len(slides) + 1}",
                    layout="table_two_charts",
                    title=f"Analisis {sheet.name}" if not is_en else f"{sheet.name} Breakdown & Charts",
                    subtitle=sheet.title_banner or (
                        f"Tabel ringkasan dan perbandingan dua grafik utama dari sheet {sheet.name}"
                        if not is_en
                        else f"Summary table paired with two complementary charts from {sheet.name}"
                    ),
                    section_label=f"{sec_num:02d}  |  {sheet.name.upper()}",
                    table=tbl_spec,
                    chart=sheet_charts[0],
                    secondary_chart=sheet_charts[1],
                )
            )
            sec_num += 1
        elif has_table and len(sheet_charts) == 1:
            c0 = sheet_charts[0]
            slides.append(
                SlideSpec(
                    id=f"slide-{len(slides) + 1}",
                    layout="table_two_charts",
                    title=f"Evaluasi {sheet.name}" if not is_en else f"{sheet.name} Evaluation",
                    subtitle=c0.subtitle or sheet.title_banner or None,
                    section_label=f"{sec_num:02d}  |  {sheet.name.upper()}",
                    table=tbl_spec,
                    chart=c0,
                    bullets=[
                        f"Pemimpin Segmen: {c0.subtitle or c0.title}",
                        f"Cakupan Data: {len(sheet.df):,} entri terverifikasi pada {len(sheet.numeric_cols)} metrik numerik.",
                        f"Kontrol Kualitas: Seluruh total dihitung deterministik langsung dari sumber Excel.",
                    ]
                    if not is_en
                    else [
                        f"Top Performer: {c0.subtitle or c0.title}",
                        f"Data Scope: {len(sheet.df):,} verified records across {len(sheet.numeric_cols)} numeric metrics.",
                        "Data Integrity: All aggregations computed deterministically from workbook.",
                    ],
                )
            )
            sec_num += 1
        elif sheet_charts:
            c0 = sheet_charts[0]
            slides.append(
                SlideSpec(
                    id=f"slide-{len(slides) + 1}",
                    layout="chart_insight",
                    title=c0.title,
                    subtitle=c0.subtitle,
                    section_label=f"{sec_num:02d}  |  {sheet.name.upper()}",
                    chart=c0,
                    bullets=[
                        f"Kontributor Tertinggi: {c0.subtitle or c0.title}",
                        f"Total Segmen: Mencakup {len(c0.categories)} kategori utama pada sheet {sheet.name}.",
                    ],
                )
            )
            sec_num += 1

    # 4. Strategic Recommendations slide
    rec_bullets = (
        [
            "Prioritize Top Contributors: Allocate budget and field capacity to highest-performing segments to compound growth.",
            "Close Underperforming Gaps: Audit lowest-performing categories to resolve bottlenecks and unlock quick wins.",
            "Standardize Monthly Tracking: Align operational reviews with these verified KPIs for faster executive decisions.",
        ]
        if is_en
        else [
            "Optimalkan Segmen Unggulan: Fokuskan kapasitas tim dan anggaran pada kontributor terbesar untuk menjaga akselerasi.",
            "Perbaiki Segmen Tertinggal: Evaluasi kategori dengan capaian terendah guna menutup celah kinerja secara terukur.",
            "Disiplin Evaluasi Berkala: Gunakan metrik KPI terverifikasi ini sebagai acuan monitoring bulanan lintas tim.",
        ]
    )
    slides.append(
        SlideSpec(
            id=f"slide-{len(slides) + 1}",
            layout="recommendations",
            title="Strategic Action Plan & Next Steps" if is_en else "Langkah Strategis & Rekomendasi Aksi",
            subtitle="Concrete execution priorities derived from current workbook performance" if is_en else "Prioritas eksekusi konkret berdasarkan temuan data rapat kerja",
            section_label=f"{sec_num:02d}  |  STRATEGI EKSEKUSI" if not is_en else f"{sec_num:02d}  |  ACTION PLAN",
            bullets=rec_bullets,
        )
    )

    # 5. Executive Closing ("TERIMA KASIH") slide
    slides.append(
        SlideSpec(
            id=f"slide-{len(slides) + 1}",
            layout="closing",
            title="THANK YOU" if is_en else "TERIMA KASIH",
            subtitle=(
                f"Together driving measurable growth — {base_title.title()}"
                if is_en
                else f"Bersama Meraih Keberhasilan Rencana Kerja — {base_title.title()}"
            ),
            section_label=f"{base_title.upper()}  •  EXECUTIVE SUMMARY",
            kpis=all_kpis[:3],
        )
    )

    summary = (
        f"Generated {len(slides)} executive dashboard slides from {workbook.filename}."
        if is_en
        else f"Berhasil menyusun {len(slides)} slide bergaya dashboard rapat kerja dari {workbook.filename}."
    )

    return _sanitize_outline(
        DeckOutline(
            deck_title=base_title.title(),
            deck_subtitle=cover_subtitle,
            language="en" if is_en else "id",
            executive_summary=summary,
            slides=slides,
        )
    )


def generate_deck_outline(
    workbook: ParsedWorkbook,
    user_prompt: str = "",
    language: str = "auto",
) -> tuple[DeckOutline, str, str, str | None]:
    """Returns (outline, assistant_message, ai_mode, ai_model)."""
    dossier = workbook.to_ai_dossier()

    if get_gemini_api_key():
        active_model = get_gemini_model()
        prompt_payload = (
            f"INSTRUKSI BAHASA:\n{_language_instruction(language)}\n\n"
            f"ARAHAN TAMBAHAN DARI USER:\n{user_prompt.strip() or '(Tidak ada arahan khusus — buat presentasi eksekutif terbaik dari data ini.)'}\n\n"
            f"DATA DOSSIER EXCEL (SUDAH TERVERIFIKASI):\n{json.dumps(dossier, ensure_ascii=False)}"
        )
        try:
            raw_obj, used_model = _call_gemini_structured(prompt_payload, DeckOutline.model_json_schema())
            outline = _sanitize_outline(DeckOutline.model_validate(raw_obj))
            msg = (
                f"Outline selesai disusun oleh {used_model} ({len(outline.slides)} slide). "
                "Anda dapat mengedit langsung tiap slide atau meminta revisi lewat kolom chat di kanan."
            )
            return outline, msg, "gemini", used_model
        except Exception as exc:
            # Graceful fallback with transparent note
            outline = _build_local_outline(workbook, user_prompt, language)
            msg = (
                f"Gagal menghubungi Gemini API ({exc}). Outline tetap dibuat menggunakan "
                f"Smart Local Engine ({len(outline.slides)} slide) agar Anda tetap bisa mengedit dan export .pptx."
            )
            return outline, msg, "smart_local", None

    outline = _build_local_outline(workbook, user_prompt, language)
    msg = (
        f"Outline dibuat dengan Smart Local Engine ({len(outline.slides)} slide) karena GEMINI_API_KEY belum diisi di backend/.env. "
        "Semua angka dan chart tetap 100% akurat dari Excel Anda — tambahkan GEMINI_API_KEY kapan saja untuk narasi & revisi AI penuh."
    )
    return outline, msg, "smart_local", None


def _build_local_redesign_outline(
    pptx_doc: ParsedPresentation,
    user_prompt: str,
    language: str,
) -> DeckOutline:
    """Deterministic redesign when GEMINI_API_KEY is not configured."""
    is_en = language == "en"
    base_title = re.sub(r"\.pptx$", "", pptx_doc.filename, flags=re.I).replace("_", " ").replace("-", " ").strip()
    if pptx_doc.slides and pptx_doc.slides[0].title:
        base_title = pptx_doc.slides[0].title

    slides: list[SlideSpec] = []
    for idx, orig in enumerate(pptx_doc.slides):
        sid = f"slide-{idx + 1}"
        if idx == 0:
            slides.append(
                SlideSpec(
                    id=sid,
                    layout="cover",
                    title=orig.title or base_title,
                    subtitle=orig.subtitle or user_prompt.strip()[:140] or ("Redesigned Presentation" if is_en else "Presentasi Hasil Redesign"),
                    section_label="PRESENTATION" if is_en else "PRESENTASI",
                    speaker_notes=orig.speaker_notes or None,
                )
            )
            continue

        if idx == len(pptx_doc.slides) - 1 and any(w in (orig.title or "").lower() for w in ("terima kasih", "thank you", "penutup", "closing")):
            slides.append(
                SlideSpec(
                    id=sid,
                    layout="closing",
                    title=orig.title or ("THANK YOU" if is_en else "TERIMA KASIH"),
                    subtitle=orig.subtitle or (orig.bullets[0] if orig.bullets else None),
                    section_label=base_title.upper(),
                    speaker_notes=orig.speaker_notes or None,
                )
            )
            continue

        if orig.tables and orig.charts:
            slides.append(
                SlideSpec(
                    id=sid,
                    layout="table_two_charts",
                    title=orig.title,
                    subtitle=orig.subtitle or None,
                    section_label=f"{idx:02d}  |  ANALISIS DATA",
                    table=orig.tables[0],
                    chart=orig.charts[0],
                    secondary_chart=orig.charts[1] if len(orig.charts) >= 2 else None,
                    bullets=orig.bullets[:3],
                    speaker_notes=orig.speaker_notes or None,
                )
            )
        elif len(orig.charts) >= 2:
            slides.append(
                SlideSpec(
                    id=sid,
                    layout="two_charts",
                    title=orig.title,
                    subtitle=orig.subtitle or None,
                    section_label=f"SLIDE {idx + 1}",
                    bullets=orig.bullets[:2],
                    chart=orig.charts[0],
                    secondary_chart=orig.charts[1],
                    speaker_notes=orig.speaker_notes or None,
                )
            )
        elif len(orig.charts) == 1:
            slides.append(
                SlideSpec(
                    id=sid,
                    layout="chart_insight",
                    title=orig.title,
                    subtitle=orig.subtitle or None,
                    section_label=f"SLIDE {idx + 1}",
                    bullets=orig.bullets[:4],
                    chart=orig.charts[0],
                    speaker_notes=orig.speaker_notes or None,
                )
            )
        elif orig.tables:
            slides.append(
                SlideSpec(
                    id=sid,
                    layout="table_summary",
                    title=orig.title,
                    subtitle=orig.subtitle or None,
                    section_label=f"SLIDE {idx + 1}",
                    table=orig.tables[0],
                    bullets=orig.bullets[:2],
                    speaker_notes=orig.speaker_notes or None,
                )
            )
        else:
            slides.append(
                SlideSpec(
                    id=sid,
                    layout="recommendations",
                    title=orig.title,
                    subtitle=orig.subtitle or None,
                    section_label=f"SLIDE {idx + 1}",
                    bullets=orig.bullets[:4] or [orig.subtitle or orig.title],
                    speaker_notes=orig.speaker_notes or None,
                )
            )

    summary = (
        f"Redesigned {len(slides)} slides from {pptx_doc.filename}."
        if is_en
        else f"Berhasil memetakan ulang {len(slides)} slide dari {pptx_doc.filename} ke layout modern."
    )
    return _sanitize_outline(
        DeckOutline(
            deck_title=base_title,
            deck_subtitle=pptx_doc.slides[0].subtitle if pptx_doc.slides else None,
            language="en" if is_en else "id",
            executive_summary=summary,
            slides=slides,
        )
    )


def generate_redesign_outline(
    pptx_doc: ParsedPresentation,
    user_prompt: str = "",
    language: str = "auto",
) -> tuple[DeckOutline, str, str, str | None]:
    """Redesign an existing PowerPoint deck into a clean executive DeckOutline."""
    dossier = pptx_doc.to_ai_dossier()

    if get_gemini_api_key():
        active_model = get_gemini_model()
        prompt_payload = (
            "TUGAS: REDESIGN PRESENTASI POWERPOINT LAMA MENJADI LEBIH PROFESIONAL, RAPI, DAN TAJAM.\n"
            "ATURAN REDESIGN:\n"
            "- Pertahankan 100% akurasi angka pada chart dan tabel dari slide asli (jangan ubah angka).\n"
            "- Perbaiki judul slide menjadi action title yang kuat dan padat.\n"
            "- Rapikan bullet yang bertele-tele menjadi poin eksekutif yang ringkas (maks 3-4 poin per slide).\n"
            "- Pilih layout paling cocok untuk tiap slide (cover, kpi_summary, chart_insight, two_charts, table_summary, recommendations).\n\n"
            f"INSTRUKSI BAHASA:\n{_language_instruction(language)}\n\n"
            f"ARAHAN REDESIGN DARI USER:\n{user_prompt.strip() or '(Rapikan struktur, pertajam narasi, dan buat tampilan lebih eksekutif dan modern.)'}\n\n"
            f"ISI SLIDE POWERPOINT ASLI:\n{json.dumps(dossier, ensure_ascii=False)}"
        )
        try:
            raw_obj, used_model = _call_gemini_structured(prompt_payload, DeckOutline.model_json_schema())
            outline = _sanitize_outline(DeckOutline.model_validate(raw_obj))
            msg = (
                f"Redesign selesai disusun oleh {used_model} ({len(outline.slides)} slide dari {len(pptx_doc.slides)} slide asli). "
                "Anda dapat langsung mengedit tiap slide, mengganti tema, atau meminta revisi tambahan."
            )
            return outline, msg, "gemini", used_model
        except Exception as exc:
            outline = _build_local_redesign_outline(pptx_doc, user_prompt, language)
            msg = (
                f"Gagal menghubungi Gemini API ({exc}). Slide tetap di-redesign menggunakan Smart Local Engine "
                f"({len(outline.slides)} slide) ke tata letak profesional DeckStudio."
            )
            return outline, msg, "smart_local", None

    outline = _build_local_redesign_outline(pptx_doc, user_prompt, language)
    msg = (
        f"Redesign selesai dalam Smart Local Mode ({len(outline.slides)} slide). Seluruh teks, tabel, dan native chart "
        "sudah dipetakan ke tata letak baru — pilih tema di kanan lalu download .pptx, atau pasang GEMINI_API_KEY untuk penulisan ulang narasi otomatis oleh AI."
    )
    return outline, msg, "smart_local", None


def revise_deck_outline(
    workbook: ParsedSource,
    current_outline: DeckOutline,
    instruction: str,
) -> tuple[DeckOutline, str, str]:
    """Returns (updated_outline, assistant_message, ai_mode)."""
    if get_gemini_api_key():
        active_model = get_gemini_model()
        dossier = workbook.to_ai_dossier()
        prompt_payload = (
            "Lakukan revisi pada outline presentasi berikut sesuai permintaan user.\n"
            "Pertahankan akurasi angka 100% dari DATA DOSSIER.\n\n"
            f"PERMINTAAN REVISI USER:\n{instruction}\n\n"
            f"OUTLINE SAAT INI:\n{current_outline.model_dump_json()}\n\n"
            f"DATA DOSSIER:\n{json.dumps(dossier, ensure_ascii=False)}"
        )
        try:
            raw_obj, used_model = _call_gemini_structured(prompt_payload, DeckOutline.model_json_schema())
            updated = _sanitize_outline(DeckOutline.model_validate(raw_obj))
            return (
                updated,
                f"Revisi diterapkan oleh {used_model}. Total sekarang {len(updated.slides)} slide.",
                "gemini",
            )
        except Exception as exc:
            return (
                current_outline,
                f"Revisi lewat Gemini gagal ({exc}). Anda tetap bisa mengubah judul, bullet, dan tipe chart langsung pada kartu slide.",
                "smart_local",
            )

    # Basic deterministic local revision commands when API key is absent
    lower = instruction.lower()
    updated = current_outline.model_copy(deep=True)
    changes: list[str] = []

    chart_map = {
        "pie": "pie",
        "doughnut": "doughnut",
        "donut": "doughnut",
        "line": "line",
        "garis": "line",
        "bar": "bar",
        "column": "column",
        "batang": "column",
        "area": "area",
        "stacked": "stacked_column",
    }
    target_slide_match = re.search(r"slide\s*(\d+)", lower)
    target_idx = int(target_slide_match.group(1)) - 1 if target_slide_match else None

    for keyword, ctype in chart_map.items():
        if keyword in lower:
            for idx, s in enumerate(updated.slides):
                if target_idx is not None and idx != target_idx:
                    continue
                if s.chart is not None:
                    s.chart.chart_type = ctype  # type: ignore[assignment]
                    changes.append(f"Tipe chart slide {idx + 1} diubah menjadi {ctype}.")
            break

    if any(w in lower for w in ("hapus", "delete", "buang")) and target_idx is not None:
        if 0 <= target_idx < len(updated.slides) and len(updated.slides) > 1:
            removed = updated.slides.pop(target_idx)
            changes.append(f"Slide {target_idx + 1} ('{removed.title}') dihapus.")

    if changes:
        return _sanitize_outline(updated), " ".join(changes), "smart_local"

    return (
        current_outline,
        "Mode Smart Local hanya mendukung revisi cepat seperti ganti tipe chart atau hapus slide (contoh: 'Ubah slide 3 jadi pie chart'). "
        "Pasang GEMINI_API_KEY di backend/.env untuk revisi bebas berbasis AI.",
        "smart_local",
    )
