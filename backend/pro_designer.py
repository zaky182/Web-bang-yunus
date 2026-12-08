"""Mode Pro: Antigravity-style AI Custom Designer using Gemini 4 Neon + raker_kit.py.

Gemini writes custom python-pptx layout code via DeckCanvas, executes it in an isolated
subprocess, validates strict OpenXML integrity, and self-heals on any error (up to 2 retries).
"""
from __future__ import annotations

import concurrent.futures
import json
import re
import subprocess
import sys
import tempfile
import time
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable

from ai_planner import _is_transient_error, _language_instruction
from config import get_gemini_api_key
from pptx_parser import parse_pptx_bytes
from raker_kit import validate_pptx_ooxml

PRO_OUTPUT_DIR = Path(__file__).parent / ".pro_outputs"
PRO_OUTPUT_DIR.mkdir(exist_ok=True)

PRO_SYSTEM_PROMPT = """Anda adalah AI Presentation Designer & Python Developer tingkat senior (gaya Rapat Kerja Eksekutif / McKinsey / Corporate Raker).
Tugas Anda: menulis skrip Python bersih yang mendefinisikan fungsi `def build_presentation(deck):` menggunakan objek `deck` (instance `raker_kit.DeckCanvas`) untuk menghasilkan file PowerPoint 16:9 yang sangat rapi, padat data, bervariasi antar slide, dan siap rapat direksi.

API `deck` (`DeckCanvas`, semua koordinat dalam INCHES, kanvas 13.333 x 7.500, area konten aman x=0.50..12.833, y=1.24..6.98):
- Warna siap pakai: `deck.PRIMARY`, `deck.ACCENT`, `deck.BLUE`, `deck.GREEN`, `deck.AMBER`, `deck.BG`, `deck.SURFACE`, `deck.TEXT`, `deck.MUTED`, `deck.BORDER`, `deck.SEMANTIC` (list 4 warna).
- `deck.add_cover_slide(title, subtitle="", badge="RAPAT KERJA  |  LAPORAN EKSEKUTIF", kpis=[{"label": "...", "value": "...", "note": "..."}], meta_left_label="UNIT / ORGANISASI", meta_left_value=None, meta_right_label="PERIODE", meta_right_value=None, sidebar_title=None, sidebar_note=None)`
- `s = deck.add_content_slide(eyebrow="01  |  JUDUL SEKSI", title="Judul Action Title", subtitle="1 kalimat insight utama berbasis angka")`
- `deck.add_closing_slide(title="TERIMA KASIH", subtitle="Kalimat penutup kuat", kpis=[{"label": "...", "value": "..."}], footer_line="...")`
- `inner_y = deck.card(s, x, y, w, h, title=None, subtitle=None, tick_color=None)` -> menggambar kartu putih berborder + opsional garis tick warna vertikal + judul + subjudul; mengembalikan koordinat `y` bagian dalam kartu.
- `deck.kpi_card(s, x, y, w, h, label, value, note="", color=None)` -> kartu KPI dengan garis aksen kiri.
- `deck.badge_item(s, x, y, w, h, badge, title, body="", color=None)` -> sub-kartu bernomor/timeline (contoh badge: `"01"`, `"02"`, `"AGU"`, `"SEP"`, `"Q1"`).
- `deck.table(s, x, y, w, h, headers, rows, merged_top_headers=None)` -> tabel korporat; `merged_top_headers` opsional berupa list tuple `(label, col_span)` yang jumlah span-nya == `len(headers)`, mis. `[("NO",1),("SALESMAN",1),("2026",2),("2027",2)]`.
- `deck.chart(s, x, y, w, h, chart_type, categories, series, highlight_max=True)` -> native chart PowerPoint. `chart_type` salah satu dari: `"column"`, `"bar"`, `"line"`, `"area"`, `"pie"`, `"doughnut"`, `"stacked_column"`. `series` berupa list tuple `[("Nama Series", [v1, v2, ...])]`. Panjang values WAJIB sama dengan `len(categories)`. Untuk `"pie"`/`"doughnut"` wajib 1 series non-negatif.
- `deck.text(s, x, y, w, h, content, size=9.5, color=None, bold=False, align="left", valign="top")`
- `deck.pill(s, x, y, w, h, text, fill, text_color="#FFFFFF", size=8.5)`
- `deck.rect(s, x, y, w, h, fill, border=None, rounded=False)`

STANDAR KUALITAS DESAIN (WAJIB DIPATUHI):
1. AKURASI ANGKA 100%: Semua angka di KPI, tabel, chart, dan narasi WAJIB diambil persis dari Data Dossier. JANGAN mengarang angka.
2. VARIASI LAYOUT KUSTOM YANG KAYA (8–12 slide):
   - Slide 1: `add_cover_slide(...)` lengkap dengan 3 `kpis` terkuat.
   - Slide 2: Executive Dashboard — 4 `kpi_card` di atas (`y=1.24, h=1.06`) + kartu grafik utama di kiri (`x=0.50, y=2.46, w=7.55, h=4.52`) + kartu 3 `badge_item` fokus utama di kanan (`x=8.25, y=2.46, w=4.58, h=4.52`).
   - Slide analisis tengah: kombinasikan secara kreatif sesuai karakter data:
     * Tabel di atas (`y=1.24, h=2.10`) + 2 kartu grafik komplementer di bawah (`y=3.50, h=3.48`, kiri `x=0.50, w=6.04`, kanan `x=6.79, w=6.04`).
     * 3–4 KPI ringkas (`y=1.24, h=0.92`) + Tabel tengah (`y=2.30, h=1.68`) + 2 kartu grafik bawah (`y=4.12, h=2.86`).
     * Timeline / Roadmap dengan `badge_item` (`Q1`/`Q2` atau `AGU`/`SEP`/`OKT`/`NOV`) + grafik tren/kumulatif.
     * Slide Strategi / Rekomendasi dengan 3–4 kartu bernomor yang terstruktur.
   - Slide terakhir: `add_closing_slide(...)` dengan 3 `kpis` penutup.
3. ANTI-OVERLAP KETAT:
   - Pastikan semua komponen berada di dalam `x: 0.50..12.83`, `y: 1.24..6.98` dan tidak saling tumpang tindih!
   - Sisakan jarak `0.14–0.22` inci antar kartu. Di dalam `card()`, mulai chart/tabel pada `inner_y` dengan tinggi `h - (inner_y - y) - 0.12`.
4. FORMAT OUTPUT:
   - Kembalikan HANYA blok kode Python murni yang mendefinisikan `def build_presentation(deck):` (tanpa import file eksternal berbahaya, tanpa `deck.save(...)` karena sistem yang akan memanggil `deck.save`)."""


@dataclass
class ProDeckResult:
    session_id: str
    pptx_path: Path
    script_code: str
    model_used: str
    slides_summary: list[dict[str, Any]]
    deck_title: str
    assistant_message: str


def _extract_python_code(raw: str) -> str:
    text = raw.strip()
    m = re.search(r"```(?:python)?\s*(.*?)```", text, flags=re.S | re.I)
    if m:
        return m.group(1).strip()
    return text


def _get_pro_gemini_client():
    key = get_gemini_api_key()
    if not key:
        return None
    from google import genai

    return genai.Client(api_key=key)


def _stream_gemini_once(
    client,
    candidate: str,
    prompt: str,
    use_low_thinking: bool,
    progress_cb: Callable[[str], None] | None = None,
) -> str:
    kwargs: dict[str, Any] = {
        "model": candidate,
        "system_instruction": PRO_SYSTEM_PROMPT,
        "input": prompt,
        "stream": True,
        "timeout": 45.0,
    }
    if use_low_thinking:
        kwargs["generation_config"] = {"thinking_level": "low"}

    stream = client.interactions.create(**kwargs)
    chunks: list[str] = []
    start_t = time.time()
    last_report = 0.0

    for event in stream:
        now = time.time()
        if now - start_t > 85:
            raise TimeoutError(f"{candidate} melebihi batas waktu 85 detik.")

        ev_type = getattr(event, "event_type", "")
        if ev_type == "step.start":
            step_obj = getattr(event, "step", None)
            if getattr(step_obj, "type", "") == "thought" and progress_cb:
                progress_cb(f"{candidate} sedang merencanakan struktur & layout slide...")
        elif ev_type == "step.delta":
            delta = getattr(event, "delta", None)
            if getattr(delta, "type", "") == "text" and getattr(delta, "text", None):
                chunks.append(delta.text)
                if progress_cb and (now - last_report >= 0.8):
                    last_report = now
                    joined = "".join(chunks)
                    slides_done = (
                        joined.count("add_cover_slide(")
                        + joined.count("add_content_slide(")
                        + joined.count("add_closing_slide(")
                    )
                    kb = max(1, len(joined) // 1024)
                    if slides_done > 0:
                        progress_cb(f"{candidate} sedang menulis kode desain... ({slides_done} slide, {kb} KB)")
                    else:
                        progress_cb(f"{candidate} sedang menulis kode desain... ({kb} KB)")

    full_text = "".join(chunks).strip()
    if not full_text:
        raise RuntimeError(f"{candidate} tidak mengembalikan kode Python.")
    return _extract_python_code(full_text)


def _run_with_hard_timeout(fn, timeout_sec: float):
    pool = concurrent.futures.ThreadPoolExecutor(max_workers=1)
    future = pool.submit(fn)
    try:
        return future.result(timeout=timeout_sec)
    except concurrent.futures.TimeoutError as exc:
        future.cancel()
        raise TimeoutError(f"Koneksi ke Gemini melebihi batas waktu {int(timeout_sec)} detik.") from exc
    finally:
        pool.shutdown(wait=False, cancel_futures=True)


def _call_gemini_code(
    prompt: str,
    preferred_model: str,
    progress_cb: Callable[[str], None] | None = None,
) -> tuple[str, str]:
    client = _get_pro_gemini_client()
    if client is None:
        raise RuntimeError("GEMINI_API_KEY belum terpasang. Pasang API Key di menu Pengaturan AI untuk memakai Mode Pro.")

    # Fallback strictly toward faster/more-available models (never upward into a congested heavy model)
    pro_order = [preferred_model] + [
        m for m in ("gemini-4-argon", "gemini-4-hydrogen", "gemini-3.5-flash-lite")
        if m != preferred_model
    ]
    last_exc: Exception | None = None
    for idx, candidate in enumerate(pro_order):
        if progress_cb:
            if idx == 0:
                progress_cb(f"Menghubungi {candidate} (streaming, batas 90 dtk)...")
            else:
                progress_cb(f"Model sebelumnya padat/timeout, beralih otomatis ke {candidate}...")
        try:
            code = _run_with_hard_timeout(
                lambda c=candidate: _stream_gemini_once(
                    client=client,
                    candidate=c,
                    prompt=prompt,
                    use_low_thinking=True,
                    progress_cb=progress_cb,
                ),
                timeout_sec=90.0,
            )
            return code, candidate
        except Exception as exc:
            msg_low = str(exc).lower()
            if "thinking" in msg_low and ("invalid" in msg_low or "unsupported" in msg_low or "400" in msg_low):
                try:
                    code = _run_with_hard_timeout(
                        lambda c=candidate: _stream_gemini_once(
                            client=client,
                            candidate=c,
                            prompt=prompt,
                            use_low_thinking=False,
                            progress_cb=progress_cb,
                        ),
                        timeout_sec=90.0,
                    )
                    return code, candidate
                except Exception as exc2:
                    exc = exc2
                    msg_low = str(exc2).lower()

            last_exc = exc
            is_retryable = _is_transient_error(exc) or any(
                k in msg_low for k in ("timeout", "timed out", "deadline", "readtimeout", "connecttimeout", "batas waktu")
            )
            if is_retryable:
                continue
            raise
    raise RuntimeError(f"Semua model Gemini sedang padat atau timeout: {last_exc}")


def _execute_pro_script(
    script_code: str,
    out_path: Path,
    theme_id: str,
    accent_color: str | None,
    company_name: str | None,
    deck_title: str,
    logo_base64: str | None,
) -> tuple[bool, str]:
    """Runs the AI-generated build_presentation(deck) script in a subprocess and validates OOXML."""
    backend_dir = Path(__file__).parent
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)
        user_script_path = tmp / "ai_deck_script.py"
        runner_path = tmp / "runner.py"
        meta_path = tmp / "meta.json"

        user_script_path.write_text(script_code, encoding="utf-8")
        meta_path.write_text(
            json.dumps(
                {
                    "out_path": str(out_path),
                    "theme_id": theme_id,
                    "accent_color": accent_color,
                    "company_name": company_name,
                    "deck_title": deck_title,
                    "logo_base64": logo_base64,
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )

        runner_code = f"""import json, sys, traceback
from pathlib import Path
sys.path.insert(0, {repr(str(backend_dir))})
sys.path.insert(0, {repr(str(tmp))})

from raker_kit import DeckCanvas, validate_pptx_ooxml
import ai_deck_script

meta = json.loads(Path({repr(str(meta_path))}).read_text(encoding="utf-8"))
deck = DeckCanvas(
    theme_id=meta["theme_id"],
    accent_color=meta["accent_color"],
    company_name=meta["company_name"],
    deck_title=meta["deck_title"],
    logo_base64=meta["logo_base64"],
)
ai_deck_script.build_presentation(deck)
if len(deck.prs.slides) == 0:
    raise ValueError("Skrip tidak menghasilkan satu pun slide.")
out = Path(meta["out_path"])
deck.save(out)
issues = validate_pptx_ooxml(out)
if issues:
    raise ValueError("OpenXML validation failed: " + "; ".join(issues[:5]))
print("PRO_BUILD_OK", len(deck.prs.slides))
"""
        runner_path.write_text(runner_code, encoding="utf-8")

        proc = subprocess.run(
            [sys.executable, str(runner_path)],
            capture_output=True,
            text=True,
            timeout=45,
        )
        if proc.returncode == 0 and "PRO_BUILD_OK" in proc.stdout:
            return True, proc.stdout.strip()
        err_msg = (proc.stderr or proc.stdout or "Unknown execution error").strip()
        return False, err_msg[-2000:]


def _summarize_generated_pptx(pptx_path: Path, filename: str) -> tuple[str, list[dict[str, Any]]]:
    parsed = parse_pptx_bytes(pptx_path.read_bytes(), filename)
    deck_title = parsed.slides[0].title if parsed.slides else filename
    summaries: list[dict[str, Any]] = []
    for s in parsed.slides:
        summaries.append(
            {
                "slide_number": s.slide_number,
                "title": s.title,
                "subtitle": s.subtitle,
                "bullets": s.bullets[:4],
                "chart_count": len(s.charts),
                "table_count": len(s.tables),
                "chart_types": [c.chart_type for c in s.charts],
            }
        )
    return deck_title, summaries


def generate_pro_deck(
    source_dossier: dict[str, Any],
    filename: str,
    user_prompt: str,
    language: str,
    theme_id: str,
    accent_color: str | None = None,
    company_name: str | None = None,
    logo_base64: str | None = None,
    preferred_model: str | None = None,
    session_id: str | None = None,
    progress_cb: Callable[[str], None] | None = None,
) -> ProDeckResult:
    if not get_gemini_api_key():
        raise RuntimeError("Mode Pro membutuhkan Gemini API Key. Silakan pasang API Key Anda lewat tombol Pengaturan AI di kanan atas.")

    sid = session_id or uuid.uuid4().hex[:12]
    out_path = PRO_OUTPUT_DIR / f"{sid}.pptx"
    model_choice = preferred_model or "gemini-4-neon"
    is_redesign = source_dossier.get("source_type") == "pptx_redesign"

    base_title = re.sub(r"\.(xlsx|xlsm|xls|pptx)$", "", filename, flags=re.I).replace("_", " ").replace("-", " ").strip() or "Presentasi Eksekutif"

    task_intro = (
        "TUGAS: REDESIGN total file PowerPoint lama berikut menjadi presentasi Corporate Raker eksekutif yang jauh lebih modern, bersih, padat data, dan visual."
        if is_redesign
        else "TUGAS: Buat presentasi PowerPoint Corporate Raker eksekutif dari data Excel berikut dengan komposisi dashboard, tabel rapi, dan grafik native yang informatif."
    )

    prompt = (
        f"{task_intro}\n\n"
        f"INSTRUKSI BAHASA:\n{_language_instruction(language)}\n\n"
        f"ARAHAN TAMBAHAN DARI USER:\n{user_prompt.strip() or '(Buat presentasi eksekutif terbaik bergaya Corporate Raker dengan 8-12 slide yang kaya visual.)'}\n\n"
        f"DATA DOSSIER TERVERIFIKASI:\n{json.dumps(source_dossier, ensure_ascii=False)}\n\n"
        "Tulis kode Python `def build_presentation(deck):` lengkap sekarang."
    )

    code, used_model = _call_gemini_code(prompt, model_choice, progress_cb=progress_cb)

    # Execute with up to 2 automatic self-healing retries
    last_err = ""
    for attempt in range(3):
        if progress_cb:
            progress_cb(f"Menjalankan skrip desain ({used_model}) & memvalidasi OpenXML...")
        ok, info = _execute_pro_script(
            script_code=code,
            out_path=out_path,
            theme_id=theme_id,
            accent_color=accent_color,
            company_name=company_name,
            deck_title=base_title,
            logo_base64=logo_base64,
        )
        if ok:
            if progress_cb:
                progress_cb("Menyusun ringkasan slide hasil generate...")
            deck_title, summaries = _summarize_generated_pptx(out_path, filename)
            msg = (
                f"Presentasi Pro selesai dirancang oleh {used_model} ({len(summaries)} slide, lolos validasi OpenXML). "
                "Anda bisa langsung mengunduh .pptx atau ketik revisi bebas di chat ini."
            )
            return ProDeckResult(
                session_id=sid,
                pptx_path=out_path,
                script_code=code,
                model_used=used_model,
                slides_summary=summaries,
                deck_title=deck_title,
                assistant_message=msg,
            )
        last_err = info
        if attempt < 2:
            if progress_cb:
                progress_cb(f"Memperbaiki error skrip secara otomatis (self-healing {attempt + 1}/2)...")
            fix_prompt = (
                f"Kode Python `build_presentation(deck)` yang Anda tulis mengalami error saat dijalankan:\n\n"
                f"ERROR:\n{last_err}\n\n"
                f"KODE SEBELUMNYA:\n```python\n{code}\n```\n\n"
                "Perbaiki error tersebut dan kembalikan kode Python `def build_presentation(deck):` yang lengkap dan bebas error."
            )
            code, used_model = _call_gemini_code(fix_prompt, used_model, progress_cb=progress_cb)

    raise RuntimeError(f"Mode Pro gagal mengeksekusi kode slide setelah 3 percobaan: {last_err}")


def revise_pro_deck(
    session_id: str,
    source_dossier: dict[str, Any],
    filename: str,
    current_code: str,
    instruction: str,
    theme_id: str,
    accent_color: str | None = None,
    company_name: str | None = None,
    logo_base64: str | None = None,
    preferred_model: str | None = None,
    progress_cb: Callable[[str], None] | None = None,
) -> ProDeckResult:
    out_path = PRO_OUTPUT_DIR / f"{session_id}.pptx"
    model_choice = preferred_model or "gemini-4-neon"
    base_title = re.sub(r"\.(xlsx|xlsm|xls|pptx)$", "", filename, flags=re.I).replace("_", " ").replace("-", " ").strip() or "Presentasi Eksekutif"

    prompt = (
        "Lakukan revisi pada skrip Python `build_presentation(deck)` berikut sesuai permintaan user.\n"
        "Pertahankan akurasi angka 100% dari DATA DOSSIER dan pastikan tidak ada komponen yang tumpang tindih.\n\n"
        f"PERMINTAAN REVISI USER:\n{instruction}\n\n"
        f"KODE SAAT INI:\n```python\n{current_code}\n```\n\n"
        f"DATA DOSSIER TERVERIFIKASI:\n{json.dumps(source_dossier, ensure_ascii=False)}\n\n"
        "Kembalikan kode Python `def build_presentation(deck):` lengkap yang sudah diperbarui."
    )

    code, used_model = _call_gemini_code(prompt, model_choice, progress_cb=progress_cb)

    last_err = ""
    for attempt in range(3):
        if progress_cb:
            progress_cb(f"Menjalankan skrip revisi ({used_model}) & memvalidasi OpenXML...")
        ok, info = _execute_pro_script(
            script_code=code,
            out_path=out_path,
            theme_id=theme_id,
            accent_color=accent_color,
            company_name=company_name,
            deck_title=base_title,
            logo_base64=logo_base64,
        )
        if ok:
            deck_title, summaries = _summarize_generated_pptx(out_path, filename)
            return ProDeckResult(
                session_id=session_id,
                pptx_path=out_path,
                script_code=code,
                model_used=used_model,
                slides_summary=summaries,
                deck_title=deck_title,
                assistant_message=f"Revisi Pro diterapkan oleh {used_model} ({len(summaries)} slide). File .pptx terbaru siap diunduh.",
            )
        last_err = info
        if attempt < 2:
            if progress_cb:
                progress_cb(f"Memperbaiki error revisi secara otomatis (self-healing {attempt + 1}/2)...")
            fix_prompt = (
                f"Kode revisi mengalami error:\n{last_err}\n\n"
                f"KODE:\n```python\n{code}\n```\n\n"
                "Perbaiki dan kembalikan kode Python `def build_presentation(deck):` yang lengkap."
            )
            code, used_model = _call_gemini_code(fix_prompt, used_model, progress_cb=progress_cb)

    raise RuntimeError(f"Revisi Pro gagal dieksekusi: {last_err}")


def rebuild_pro_with_theme(
    session_id: str,
    filename: str,
    current_code: str,
    theme_id: str,
    accent_color: str | None = None,
    company_name: str | None = None,
    logo_base64: str | None = None,
) -> tuple[Path, list[dict[str, Any]]]:
    """Re-executes the existing Pro Python script with a new theme/logo/accent in <1s without calling Gemini!"""
    out_path = PRO_OUTPUT_DIR / f"{session_id}.pptx"
    base_title = re.sub(r"\.(xlsx|xlsm|xls|pptx)$", "", filename, flags=re.I).replace("_", " ").replace("-", " ").strip() or "Presentasi Eksekutif"
    ok, info = _execute_pro_script(
        script_code=current_code,
        out_path=out_path,
        theme_id=theme_id,
        accent_color=accent_color,
        company_name=company_name,
        deck_title=base_title,
        logo_base64=logo_base64,
    )
    if not ok:
        raise RuntimeError(f"Gagal menerapkan tema baru: {info}")
    _, summaries = _summarize_generated_pptx(out_path, filename)
    return out_path, summaries
