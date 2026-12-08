import React, { useRef, useState } from "react";
import type { ThemeSpec } from "../types";

interface SimpleProStudioProps {
  themes: ThemeSpec[];
  selectedThemeId: string;
  onSelectTheme: (id: string) => void;
  accentColor: string;
  onChangeAccentColor: (val: string) => void;
  companyName: string;
  onChangeCompanyName: (val: string) => void;
  logoBase64: string;
  onChangeLogo: (val: string) => void;
  language: string;
  onChangeLanguage: (val: string) => void;
  prompt: string;
  onChangePrompt: (val: string) => void;
  file: File | null;
  onSelectFile: (file: File | null) => void;
  isLoadingPro: boolean;
  proStage: string;
  proElapsed: number;
  onCancelPro: () => void;
  isLoadingFast: boolean;
  error: string | null;
  geminiConfigured: boolean;
  onOpenAiSettings: () => void;
  onRunPro: () => void;
  onRunFast: () => void;
}

const EXCEL_PRESETS = [
  {
    label: "Rapat Kerja Eksekutif",
    text: "Buat presentasi Rapat Kerja 8-10 slide bergaya Corporate Raker: Cover dengan 3 KPI, Executive Dashboard, slide tabel + dual chart per sheet, strategi eksekusi, dan slide penutup Terima Kasih.",
  },
  {
    label: "Analisis Penjualan & Target",
    text: "Fokus pada evaluasi realisasi vs target, tren pertumbuhan, kontribusi per wilayah/segmen, dan rekomendasi aksi konkret.",
  },
  {
    label: "Ringkas 6 Slide Padat",
    text: "Buat versi ringkas 6 slide padat untuk direksi dengan KPI utama, grafik perbandingan terpenting, dan kesimpulan.",
  },
];

const PPTX_PRESETS = [
  {
    label: "Redesign Total Corporate Raker",
    text: "Redesign total seluruh slide ke gaya Corporate Raker yang modern, bersih, dan padat data. Pertahankan 100% angka chart dan tabel asli, perbaiki judul jadi action title.",
  },
  {
    label: "Padatkan & Perkuat Visual",
    text: "Rapikan teks yang terlalu panjang menjadi poin eksekutif bernomor (01, 02, 03), lengkapi dengan grafik native dan tabel yang mudah dibaca.",
  },
  {
    label: "Redesign + Bahasa Inggris",
    text: "Redesign seluruh tata letak sekaligus terjemahkan dan poles narasinya ke Bahasa Inggris eksekutif.",
  },
];

export const SimpleProStudio: React.FC<SimpleProStudioProps> = ({
  themes,
  selectedThemeId,
  onSelectTheme,
  accentColor,
  onChangeAccentColor,
  companyName,
  onChangeCompanyName,
  logoBase64,
  onChangeLogo,
  language,
  onChangeLanguage,
  prompt,
  onChangePrompt,
  file,
  onSelectFile,
  isLoadingPro,
  proStage,
  proElapsed,
  onCancelPro,
  isLoadingFast,
  error,
  geminiConfigured,
  onOpenAiSettings,
  onRunPro,
  onRunFast,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const logoInputRef = useRef<HTMLInputElement>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [showBranding, setShowBranding] = useState(false);

  const isPptx = Boolean(file && file.name.toLowerCase().endsWith(".pptx"));
  const presets = isPptx ? PPTX_PRESETS : EXCEL_PRESETS;
  const busy = isLoadingPro || isLoadingFast;

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const dropped = e.dataTransfer.files?.[0];
    if (dropped) onSelectFile(dropped);
  };

  const handleLogoUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const img = e.target.files?.[0];
    if (!img) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === "string") onChangeLogo(reader.result);
    };
    reader.readAsDataURL(img);
  };

  return (
    <main className="mx-auto max-w-3xl px-5 py-10 sm:px-6">
      {/* Minimal Hero */}
      <div className="mb-7 text-center">
        <h1 className="font-serif text-3xl font-semibold tracking-tight text-ink sm:text-4xl">
          Excel atau PowerPoint → Slide Eksekutif
        </h1>
        <p className="mx-auto mt-2 max-w-xl text-sm text-muted">
          Upload file <span className="font-semibold text-ink">.xlsx</span> untuk membuat presentasi baru atau{" "}
          <span className="font-semibold text-ink">.pptx</span> untuk redesign total dengan{" "}
          <span className="font-semibold text-ink">Mode Pro (Gemini 4 Neon)</span>.
        </p>
      </div>

      {!geminiConfigured && (
        <div className="mb-5 flex flex-col items-start justify-between gap-3 rounded-xl border border-amber-300 bg-amber-50 px-4 py-3 text-xs text-amber-950 sm:flex-row sm:items-center">
          <div>
            <span className="font-semibold">Mode Pro membutuhkan Gemini API Key.</span> Pasang kunci dari Google AI Studio untuk hasil setara Antigravity.
          </div>
          <button
            type="button"
            onClick={onOpenAiSettings}
            className="shrink-0 rounded-lg bg-brand px-3.5 py-1.5 font-semibold text-white hover:bg-brand/90"
          >
            Pasang API Key
          </button>
        </div>
      )}

      {error && (
        <div className="mb-5 rounded-xl border border-red-300 bg-red-50 px-4 py-3 text-sm text-red-900">
          {error}
        </div>
      )}

      {/* Main Single-Card Studio */}
      <div className="rounded-2xl border border-line bg-white p-6 shadow-sm space-y-5">
        {/* 1. Single Smart Dropzone */}
        <div
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={handleDrop}
          onClick={() => !busy && fileInputRef.current?.click()}
          className={`cursor-pointer rounded-xl border-2 border-dashed px-6 py-7 text-center transition ${
            isDragging
              ? "border-brand bg-brand/5"
              : file
              ? "border-emerald-500/60 bg-emerald-50/30"
              : "border-line bg-paper/60 hover:border-brand/50 hover:bg-paper"
          }`}
        >
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xlsm,.pptx"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) onSelectFile(f);
            }}
          />

          {file ? (
            <div className="flex flex-col items-center gap-1.5">
              <span
                className={`rounded-md px-2.5 py-0.5 text-[11px] font-semibold text-white ${
                  isPptx ? "bg-accent" : "bg-brand"
                }`}
              >
                {isPptx ? "Redesign PowerPoint (.pptx)" : "Buat Baru dari Excel (.xlsx)"}
              </span>
              <div className="mt-1 text-sm font-semibold text-ink">{file.name}</div>
              <div className="text-xs text-muted tabular-nums">
                {(file.size / 1024).toFixed(1)} KB · Klik untuk ganti file
              </div>
            </div>
          ) : (
            <div className="flex flex-col items-center gap-1.5">
              <div className="flex h-10 w-10 items-center justify-center rounded-lg border border-line bg-white text-brand">
                <svg width="20" height="20" viewBox="0 0 24 24" fill="none" aria-hidden="true">
                  <path
                    d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M17 8l-5-5-5 5M12 3v12"
                    stroke="currentColor"
                    strokeWidth="1.8"
                    strokeLinecap="round"
                    strokeLinejoin="round"
                  />
                </svg>
              </div>
              <div className="text-sm font-semibold text-ink">
                Tarik file Excel (.xlsx) atau PowerPoint (.pptx) ke sini
              </div>
              <div className="text-xs text-muted">
                Otomatis mendeteksi mode Buat Baru (Excel) atau Redesign (PowerPoint)
              </div>
            </div>
          )}
        </div>

        {/* 2. Prompt Box */}
        <div>
          <div className="mb-1.5 flex items-center justify-between">
            <label htmlFor="simple-prompt" className="text-xs font-semibold text-ink">
              Arahan Presentasi <span className="font-normal text-muted">(Opsional)</span>
            </label>
            {prompt && (
              <button
                type="button"
                onClick={() => onChangePrompt("")}
                className="text-xs text-muted hover:text-ink"
              >
                Bersihkan
              </button>
            )}
          </div>
          <textarea
            id="simple-prompt"
            rows={3}
            disabled={busy}
            value={prompt}
            onChange={(e) => onChangePrompt(e.target.value)}
            placeholder={
              isPptx
                ? "Contoh: Redesign bergaya Rapat Kerja Corporate, pertahankan semua angka, buat timeline 4 bulan di slide piutang..."
                : "Contoh: Fokuskan ke evaluasi target vs realisasi, tambahkan rekomendasi strategi tiap wilayah..."
            }
            className="w-full rounded-xl border border-line bg-paper/50 px-3.5 py-2.5 text-sm text-ink placeholder:text-muted/60 focus:border-brand focus:bg-white focus:outline-none"
          />
          <div className="mt-2 flex flex-wrap gap-1.5">
            {presets.map((p) => (
              <button
                key={p.label}
                type="button"
                disabled={busy}
                onClick={() => onChangePrompt(p.text)}
                className="rounded-md border border-line bg-paper px-2.5 py-1 text-[11px] font-medium text-ink transition hover:border-brand hover:bg-white"
              >
                {p.label}
              </button>
            ))}
          </div>
        </div>

        {/* 3. Compact Settings Row (Theme + Language + Branding Toggle) */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-line pt-4">
          {/* Theme Pills */}
          <div className="flex flex-wrap items-center gap-1.5">
            {themes.map((t) => {
              const active = t.id === selectedThemeId;
              return (
                <button
                  key={t.id}
                  type="button"
                  disabled={busy}
                  onClick={() => onSelectTheme(t.id)}
                  className={`flex items-center gap-1.5 rounded-lg border px-2.5 py-1.5 text-xs font-medium transition ${
                    active
                      ? "border-brand bg-brand text-white"
                      : "border-line bg-paper text-ink hover:border-ink/40"
                  }`}
                >
                  <span
                    className="h-2.5 w-2.5 rounded-full border border-white/40"
                    style={{ backgroundColor: t.accent }}
                  />
                  {t.name}
                </button>
              );
            })}
          </div>

          <div className="flex items-center gap-2">
            {/* Compact Language Select */}
            <select
              value={language}
              disabled={busy}
              onChange={(e) => onChangeLanguage(e.target.value)}
              aria-label="Bahasa Output"
              className="rounded-lg border border-line bg-paper px-2.5 py-1.5 text-xs font-medium text-ink focus:border-brand focus:outline-none"
            >
              <option value="auto">Bahasa: Auto</option>
              <option value="id">Bahasa: Indonesia</option>
              <option value="en">Bahasa: English</option>
            </select>

            {/* Collapsible Branding Button */}
            <button
              type="button"
              onClick={() => setShowBranding((v) => !v)}
              className={`rounded-lg border px-2.5 py-1.5 text-xs font-medium transition ${
                showBranding || companyName || logoBase64 || accentColor
                  ? "border-brand/50 bg-brand/5 text-brand"
                  : "border-line bg-paper text-muted hover:text-ink"
              }`}
            >
              {showBranding ? "Tutup Branding" : "Logo & Branding"}
            </button>
          </div>
        </div>

        {/* Collapsible Branding Drawer */}
        {showBranding && (
          <div className="grid grid-cols-1 gap-3 rounded-xl border border-line bg-paper/60 p-4 sm:grid-cols-3">
            <div>
              <label className="mb-1 block text-[11px] font-medium text-muted">Nama Perusahaan</label>
              <input
                type="text"
                value={companyName}
                onChange={(e) => onChangeCompanyName(e.target.value)}
                placeholder="PT Nusantara Karya"
                className="w-full rounded-md border border-line bg-white px-2.5 py-1.5 text-xs text-ink focus:border-brand focus:outline-none"
              />
            </div>
            <div>
              <label className="mb-1 block text-[11px] font-medium text-muted">Warna Aksen</label>
              <div className="flex items-center gap-2">
                <input
                  type="color"
                  value={accentColor || "#C50B22"}
                  onChange={(e) => onChangeAccentColor(e.target.value)}
                  className="h-7 w-9 cursor-pointer rounded border border-line bg-white p-0.5"
                />
                <span className="font-mono text-[11px] text-muted">{accentColor || "Default"}</span>
                {accentColor && (
                  <button
                    type="button"
                    onClick={() => onChangeAccentColor("")}
                    className="ml-auto text-[11px] text-muted hover:text-ink"
                  >
                    Reset
                  </button>
                )}
              </div>
            </div>
            <div>
              <label className="mb-1 block text-[11px] font-medium text-muted">Logo (PNG/JPG)</label>
              <div className="flex items-center gap-2">
                <input
                  ref={logoInputRef}
                  type="file"
                  accept="image/png,image/jpeg,image/webp"
                  className="hidden"
                  onChange={handleLogoUpload}
                />
                <button
                  type="button"
                  onClick={() => logoInputRef.current?.click()}
                  className="rounded-md border border-line bg-white px-2.5 py-1.5 text-xs font-medium text-ink hover:border-brand"
                >
                  {logoBase64 ? "Ganti Logo" : "Upload Logo"}
                </button>
                {logoBase64 && (
                  <button
                    type="button"
                    onClick={() => onChangeLogo("")}
                    className="text-xs text-red-700 hover:underline"
                  >
                    Hapus
                  </button>
                )}
              </div>
            </div>
          </div>
        )}

        {/* Loading State Banner with Live Stage & Elapsed Timer */}
        {isLoadingPro && (
          <div className="flex flex-col gap-2 rounded-xl border border-brand/25 bg-brand/[0.04] px-4 py-3.5 text-xs text-ink sm:flex-row sm:items-center sm:justify-between">
            <div>
              <div className="flex items-center gap-2 font-semibold">
                <span className="h-2 w-2 animate-pulse rounded-full bg-brand" />
                <span>{proStage || "Mode Pro sedang merancang slide kustom..."}</span>
              </div>
              <p className="mt-1 text-muted tabular-nums">
                Waktu berjalan: <strong>{proElapsed} detik</strong> · Berjalan di background (anti-timeout Dokploy)
              </p>
            </div>
            <button
              type="button"
              onClick={onCancelPro}
              className="shrink-0 rounded-lg border border-line bg-white px-3 py-1.5 text-xs font-semibold text-ink hover:border-red-400 hover:text-red-700"
            >
              Batalkan
            </button>
          </div>
        )}

        {/* 4. Action Buttons */}
        <div className="flex flex-col gap-2.5 pt-1 sm:flex-row sm:items-center">
          <button
            type="button"
            disabled={!file || busy || !geminiConfigured}
            onClick={onRunPro}
            className="flex-1 rounded-xl bg-brand px-5 py-3 text-sm font-semibold text-white transition hover:bg-brand/90 disabled:cursor-not-allowed disabled:opacity-45"
          >
            {isLoadingPro
              ? "Merancang Presentasi Pro..."
              : isPptx
              ? "Redesign dengan Mode Pro (Gemini Neon)"
              : "Buat Presentasi Mode Pro (Gemini Neon)"}
          </button>

          <button
            type="button"
            disabled={!file || busy}
            onClick={onRunFast}
            title="Mode cepat berbasis template (tetap jalan tanpa API key)"
            className="rounded-xl border border-line bg-paper px-4 py-3 text-xs font-semibold text-ink transition hover:border-brand hover:bg-white disabled:cursor-not-allowed disabled:opacity-45"
          >
            {isLoadingFast ? "Menyusun..." : "Mode Cepat (Template)"}
          </button>
        </div>
      </div>
    </main>
  );
};
