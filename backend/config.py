import os
from dataclasses import dataclass
from pathlib import Path
from dotenv import load_dotenv, set_key

ENV_PATH = Path(__file__).parent / ".env"
load_dotenv(dotenv_path=ENV_PATH)

AVAILABLE_MODELS = [
    {
        "id": "gemini-4-hydrogen",
        "name": "Gemini 4 Hydrogen",
        "description": "Cepat dan seimbang untuk analisis Excel, redesign slide, dan revisi interaktif.",
    },
    {
        "id": "gemini-4-argon",
        "name": "Gemini 4 Argon",
        "description": "Penalaran analitis lebih dalam untuk laporan bisnis dan keuangan kompleks.",
    },
    {
        "id": "gemini-4-neon",
        "name": "Gemini 4 Neon",
        "description": "Kualitas narasi eksekutif dan struktur presentasi tertinggi.",
    },
    {
        "id": "gemini-3.5-flash-lite",
        "name": "Gemini 3.5 Flash-Lite",
        "description": "Paling ringan, cepat, dan jarang terkena antrean trafik (cocok untuk Free tier).",
    },
]


def get_gemini_api_key() -> str:
    return os.getenv("GEMINI_API_KEY", "").strip()


def get_gemini_model() -> str:
    return os.getenv("GEMINI_MODEL", "gemini-4-hydrogen").strip() or "gemini-4-hydrogen"


def get_masked_api_key() -> str | None:
    key = get_gemini_api_key()
    if not key:
        return None
    if len(key) <= 8:
        return "****"
    return f"{key[:4]}...{key[-4:]}"


def save_ai_settings(api_key: str | None, model: str | None) -> None:
    if not ENV_PATH.exists():
        ENV_PATH.write_text("", encoding="utf-8")

    if api_key is not None:
        clean_key = api_key.strip()
        os.environ["GEMINI_API_KEY"] = clean_key
        set_key(str(ENV_PATH), "GEMINI_API_KEY", clean_key)

    if model is not None:
        clean_model = model.strip() or "gemini-4-hydrogen"
        os.environ["GEMINI_MODEL"] = clean_model
        set_key(str(ENV_PATH), "GEMINI_MODEL", clean_model)


@dataclass(frozen=True)
class ThemeSpec:
    id: str
    name: str
    description: str
    is_dark: bool
    bg: str
    surface: str
    primary: str
    accent: str
    text: str
    text_muted: str
    border: str
    cover_bg: str
    cover_text: str
    chart_palette: tuple[str, ...]
    font_heading: str
    font_body: str


THEMES: dict[str, ThemeSpec] = {
    "corporate_raker": ThemeSpec(
        id="corporate_raker",
        name="Corporate Raker",
        description="Gaya rapat kerja eksekutif: navy-crimson, kartu putih di atas kanvas sejuk, dashboard padat.",
        is_dark=False,
        bg="#F7F8FB",
        surface="#FFFFFF",
        primary="#251E52",
        accent="#C50B22",
        text="#171236",
        text_muted="#5E677D",
        border="#DCE1ED",
        cover_bg="#171236",
        cover_text="#FFFFFF",
        chart_palette=("#251E52", "#C50B22", "#3B6EB5", "#0F8A5F", "#D97706", "#64748B"),
        font_heading="Segoe UI",
        font_body="Segoe UI",
    ),
    "executive_navy": ThemeSpec(
        id="executive_navy",
        name="Executive Navy",
        description="Korporat klasik dengan navy dalam dan aksen emas hangat.",
        is_dark=False,
        bg="#F4F6FA",
        surface="#FFFFFF",
        primary="#0F2942",
        accent="#C88A1E",
        text="#0F172A",
        text_muted="#475569",
        border="#CBD5E1",
        cover_bg="#0F2942",
        cover_text="#FFFFFF",
        chart_palette=("#0F2942", "#2563EB", "#C88A1E", "#0D9488", "#64748B", "#DC2626"),
        font_heading="Segoe UI",
        font_body="Segoe UI",
    ),
    "clean_minimal": ThemeSpec(
        id="clean_minimal",
        name="Clean Minimal",
        description="Bersih, kontras tinggi, fokus penuh pada angka dan grafik.",
        is_dark=False,
        bg="#F5F5F7",
        surface="#FFFFFF",
        primary="#18181B",
        accent="#C2410C",
        text="#18181B",
        text_muted="#52525B",
        border="#E4E4E7",
        cover_bg="#18181B",
        cover_text="#FFFFFF",
        chart_palette=("#18181B", "#C2410C", "#0F766E", "#4F46E5", "#71717A", "#D97706"),
        font_heading="Segoe UI",
        font_body="Segoe UI",
    ),
    "modern_emerald": ThemeSpec(
        id="modern_emerald",
        name="Modern Emerald",
        description="Segar dan analitis untuk laporan pertumbuhan & keuangan.",
        is_dark=False,
        bg="#F3F8F6",
        surface="#FFFFFF",
        primary="#064E3B",
        accent="#059669",
        text="#0F172A",
        text_muted="#475569",
        border="#D1FAE5",
        cover_bg="#064E3B",
        cover_text="#FFFFFF",
        chart_palette=("#064E3B", "#059669", "#0D9488", "#D97706", "#334155", "#65A30D"),
        font_heading="Segoe UI",
        font_body="Segoe UI",
    ),
    "slate_dark": ThemeSpec(
        id="slate_dark",
        name="Dark Boardroom",
        description="Gelap modern dengan aksen biru terang untuk layar presentasi besar.",
        is_dark=True,
        bg="#0F172A",
        surface="#1E293B",
        primary="#38BDF8",
        accent="#F59E0B",
        text="#F8FAFC",
        text_muted="#94A3B8",
        border="#334155",
        cover_bg="#020617",
        cover_text="#F8FAFC",
        chart_palette=("#38BDF8", "#F59E0B", "#34D399", "#A78BFA", "#FB7185", "#94A3B8"),
        font_heading="Segoe UI",
        font_body="Segoe UI",
    ),
}


def get_theme(theme_id: str) -> ThemeSpec:
    return THEMES.get(theme_id, THEMES["corporate_raker"])
