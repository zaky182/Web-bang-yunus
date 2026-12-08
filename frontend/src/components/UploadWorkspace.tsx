import React, { useRef, useState } from "react";
import type { SourceMode, ThemeSpec } from "../types";

interface UploadWorkspaceProps {
  sourceMode: SourceMode;
  onChangeSourceMode: (mode: SourceMode) => void;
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
  isLoading: boolean;
  error: string | null;
  geminiConfigured: boolean;
  onOpenAiSettings: () => void;
  onAnalyze: () => void;
}

const EXCEL_PRESETS = [
  {
    label: "Ringkasan Eksekutif",
    text: "Buat ringkasan eksekutif maksimal 7 slide untuk direksi. Soroti pencapaian utama, perbandingan tren, dan 3 rekomendasi aksi prioritas.",
  },
  {
    label: "Laporan Penjualan",
    text: "Fokus pada performa penjualan, pencapaian terhadap target, kontribusi per wilayah/kategori, dan identifikasi area pertumbuhan terbesar.",
  },
  {
    label: "Analisis Keuangan",
    text: "Tekankan efisiensi biaya, margin keuntungan, arus pendapatan per periode, serta perbandingan kinerja antar segmen secara ketat dan analitis.",
  },
  {
    label: "Ringkas 5 Slide",
    text: "Buat presentasi singkat padat sebanyak 5 slide saja: Cover, KPI Utama, 2 Slide Chart Paling Penting, dan Kesimpulan.",
  },
];

const PPTX_PRESETS = [
  {
    label: "Modernisasi & Rapikan Total",
    text: "Redesign seluruh slide agar lebih modern, bersih, dan bergaya presentasi eksekutif. Pertahankan semua angka chart dan tabel asli.",
  },
  {
    label: "Ringkas Jadi Versi Direksi",
    text: "Padatkan teks yang terlalu panjang menjadi poin eksekutif maksimal 3-4 bullet per slide dengan judul berbasis insight (action title).",
  },
  {
    label: "Perkuat Visual Chart",
    text: "Optimalkan tipe chart agar lebih mudah dibaca dan gabungkan slide yang redundan tanpa menghilangkan temuan data penting.",
  },
  {
    label: "Redesign + Bahasa Inggris",
    text: "Rapikan tata letak seluruh slide sekaligus terjemahkan dan poles narasinya ke Bahasa Inggris bisnis yang natural dan profesional.",
  },
];

export const UploadWorkspace: React.FC<UploadWorkspaceProps> = ({
  sourceMode,
  onChangeSourceMode,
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
  isLoading,
  error,
  geminiConfigured,
  onOpenAiSettings,
  onAnalyze,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const logoInputRef = useRef<HTMLInputElement>(null);
  const [isDragging, setIsDragging] = useState(false);

  const isPptx = sourceMode === "pptx";
  const presets = isPptx ? PPTX_PRESETS : EXCEL_PRESETS;

  const handleFilePick = (picked: File | undefined) => {
    if (!picked) return;
    const lower = picked.name.toLowerCase();
    if (lower.endsWith(".pptx") && sourceMode !== "pptx") {
      onChangeSourceMode("pptx");
    } else if ((lower.endsWith(".xlsx") || lower.endsWith(".xlsm")) && sourceMode !== "excel") {
      onChangeSourceMode("excel");
    }
    onSelectFile(picked);
  };

  const handleModeSwitch = (nextMode: SourceMode) => {
    if (nextMode === sourceMode) return;
    onChangeSourceMode(nextMode);
    if (file) {
      const lower = file.name.toLowerCase();
      const matches = nextMode === "pptx" ? lower.endsWith(".pptx") : lower.endsWith(".xlsx") || lower.endsWith(".xlsm");
      if (!matches) onSelectFile(null);
    }
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const dropped = e.dataTransfer.files?.[0];
    if (dropped) handleFilePick(dropped);
  };

  const handleLogoUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const img = e.target.files?.[0];
    if (!img) return;
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === "string") {
        onChangeLogo(reader.result);
      }
    };
    reader.readAsDataURL(img);
  };

  return (
    <main className="mx-auto max-w-7xl px-5 py-8 sm:px-8">
      {/* Editorial Intro + Mode Selector */}
      <div className="mb-8 flex flex-col gap-5 lg:flex-row lg:items-end lg:justify-between">
        <div className="max-w-2xl">
          <h1 className="font-serif text-3xl font-semibold tracking-tight text-ink sm:text-4xl">
            {isPptx
              ? "Redesign file PowerPoint lama menjadi presentasi modern."
              : "Ubah file Excel menjadi presentasi PowerPoint siap rapat."}
          </h1>
          <p className="mt-2.5 text-sm leading-relaxed text-muted sm:text-base">
            {isPptx
              ? "Upload file .pptx yang sudah ada. Sistem akan membaca seluruh teks, tabel, dan native chart, merapikan struktur serta visualnya ke tema baru, lalu mengekspor .pptx siap pakai."
              : "Upload workbook multi-sheet Anda. Sistem akan mengekstrak tabel, menghitung agregasi secara akurat, menyusun outline untuk Anda tinjau, lalu mengekspor .pptx dengan native chart."}
          </p>
        </div>

        {/* Source Mode Switcher */}
        <div className="inline-flex shrink-0 rounded-xl border border-line bg-white p-1.5 shadow-sm">
          <button
            type="button"
            onClick={() => handleModeSwitch("excel")}
            className={`rounded-lg px-4 py-2 text-xs font-semibold transition ${
              !isPptx
                ? "bg-brand text-white"
                : "text-muted hover:text-ink"
            }`}
          >
            Buat dari Excel (.xlsx)
          </button>
          <button
            type="button"
            onClick={() => handleModeSwitch("pptx")}
            className={`rounded-lg px-4 py-2 text-xs font-semibold transition ${
              isPptx
                ? "bg-accent text-white"
                : "text-muted hover:text-ink"
            }`}
          >
            Redesign PowerPoint (.pptx)
          </button>
        </div>
      </div>

      {!geminiConfigured && (
        <div className="mb-6 flex flex-col gap-3 rounded-lg border border-amber-300 bg-amber-50/90 px-4 py-3 text-xs text-amber-950 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <span className="font-semibold">AI Gemini belum terpasang (Smart Local Mode):</span>{" "}
            Hubungkan <strong>Gemini API Key</strong> dari akun Google Anda agar judul, insight, narasi slide, dan redesign jauh lebih tajam dan cerdas.
          </div>
          <button
            type="button"
            onClick={onOpenAiSettings}
            className="shrink-0 rounded-md bg-brand px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-brand/90"
          >
            Pasang Gemini API Key
          </button>
        </div>
      )}

      {error && (
        <div className="mb-6 rounded-lg border border-red-300 bg-red-50 px-4 py-3 text-sm text-red-900">
          {error}
        </div>
      )}

      <div className="grid grid-cols-1 gap-7 lg:grid-cols-12">
        {/* Left Column: Excel Upload + Optional Prompt Box */}
        <section className="space-y-6 lg:col-span-7">
          {/* Source File Dropzone */}
          <div className="rounded-xl border border-line bg-white p-6">
            <div className="mb-3 flex items-center justify-between">
              <h2 className="text-sm font-semibold text-ink">
                {isPptx ? "1. File PowerPoint untuk Redesign" : "1. File Excel Sumber"}
              </h2>
              <span className="text-xs text-muted">
                {isPptx ? "Mendukung PowerPoint (.pptx)" : "Mendukung multi-sheet (.xlsx, .xlsm)"}
              </span>
            </div>

            <div
              onDragOver={(e) => {
                e.preventDefault();
                setIsDragging(true);
              }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={handleDrop}
              onClick={() => fileInputRef.current?.click()}
              className={`cursor-pointer rounded-lg border-2 border-dashed p-7 text-center transition ${
                isDragging
                  ? "border-brand bg-brand/5"
                  : file
                  ? "border-emerald-500/60 bg-emerald-50/40"
                  : "border-line bg-paper/60 hover:border-brand/50 hover:bg-paper"
              }`}
            >
              <input
                ref={fileInputRef}
                type="file"
                accept={isPptx ? ".pptx" : ".xlsx,.xlsm,.pptx"}
                className="hidden"
                onChange={(e) => handleFilePick(e.target.files?.[0])}
              />

              {file ? (
                <div className="flex flex-col items-center gap-2">
                  <div
                    className={`flex h-11 w-11 items-center justify-center rounded-lg text-white ${
                      isPptx ? "bg-accent" : "bg-emerald-700"
                    }`}
                  >
                    <svg width="22" height="22" viewBox="0 0 24 24" fill="none" aria-hidden="true">
                      <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" stroke="currentColor" strokeWidth="1.8" />
                      <path d="M14 2v6h6M8 14h8M8 18h5" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
                    </svg>
                  </div>
                  <div className="text-sm font-semibold text-ink">{file.name}</div>
                  <div className="text-xs text-muted tabular-nums">
                    {(file.size / 1024).toFixed(1)} KB · Klik untuk mengganti file
                  </div>
                </div>
              ) : (
                <div className="flex flex-col items-center gap-2">
                  <div className="flex h-11 w-11 items-center justify-center rounded-lg border border-line bg-white text-brand">
                    <svg width="22" height="22" viewBox="0 0 24 24" fill="none" aria-hidden="true">
                      <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M17 8l-5-5-5 5M12 3v12" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" />
                    </svg>
                  </div>
                  <div className="text-sm font-semibold text-ink">
                    {isPptx
                      ? "Tarik file PowerPoint (.pptx) ke sini, atau klik untuk memilih"
                      : "Tarik file Excel (.xlsx) ke sini, atau klik untuk memilih"}
                  </div>
                  <div className="text-xs text-muted">
                    {isPptx
                      ? "Teks, bullet, tabel, dan native chart di slide lama akan diekstrak & ditata ulang"
                      : "Kop/judul baris atas, merged cells, dan banyak sheet akan dibaca otomatis"}
                  </div>
                </div>
              )}
            </div>
          </div>

          {/* Optional Prompt Box */}
          <div className="rounded-xl border border-line bg-white p-6">
            <div className="mb-2 flex items-center justify-between">
              <label htmlFor="prompt-box" className="text-sm font-semibold text-ink">
                {isPptx ? "2. Arahan Redesign" : "2. Arahan Presentasi"}{" "}
                <span className="font-normal text-muted">(Opsional)</span>
              </label>
              {prompt && (
                <button
                  type="button"
                  onClick={() => onChangePrompt("")}
                  className="text-xs font-medium text-muted hover:text-ink"
                >
                  Kosongkan
                </button>
              )}
            </div>
            <p className="mb-3 text-xs text-muted">
              {isPptx
                ? "Kosongkan untuk redesign bersih otomatis, atau beri instruksi spesifik (mis. ringkas bullet, gabungkan slide mirip, ubah nada jadi formal)."
                : "Kosongkan jika ingin AI otomatis menyusun struktur terbaik, atau tulis fokus khusus (audiens, jumlah slide, metrik yang ingin ditonjolkan)."}
            </p>

            <textarea
              id="prompt-box"
              rows={4}
              value={prompt}
              onChange={(e) => onChangePrompt(e.target.value)}
              placeholder={
                isPptx
                  ? "Contoh: Rapikan teks yang terlalu padat, buat judul lebih tegas berbasis insight, dan pertahankan semua data grafik..."
                  : "Contoh: Fokuskan ke perbandingan pencapaian target per wilayah, gunakan gaya bahasa rapat direksi, maksimal 7 slide..."
              }
              className="w-full rounded-lg border border-line bg-paper/50 px-3.5 py-2.5 text-sm text-ink placeholder:text-muted/60 focus:border-brand focus:bg-white focus:outline-none"
            />

            <div className="mt-3 flex flex-wrap gap-2">
              {presets.map((preset) => (
                <button
                  key={preset.label}
                  type="button"
                  onClick={() => onChangePrompt(preset.text)}
                  className="rounded-md border border-line bg-paper px-2.5 py-1.5 text-xs font-medium text-ink transition hover:border-brand hover:bg-white"
                >
                  {preset.label}
                </button>
              ))}
            </div>
          </div>
        </section>

        {/* Right Column: Theme, Language, Branding & CTA */}
        <aside className="space-y-6 lg:col-span-5">
          <div className="rounded-xl border border-line bg-white p-6 space-y-5">
            <div>
              <h2 className="text-sm font-semibold text-ink">3. Tema &amp; Identitas Slide</h2>
              <p className="mt-0.5 text-xs text-muted">
                Dapat diubah kembali nanti di tahap preview sebelum download.
              </p>
            </div>

            {/* Theme Swatches */}
            <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
              {themes.map((t) => {
                const active = t.id === selectedThemeId;
                return (
                  <button
                    key={t.id}
                    type="button"
                    onClick={() => onSelectTheme(t.id)}
                    className={`flex items-start gap-3 rounded-lg border p-2.5 text-left transition ${
                      active
                        ? "border-brand bg-brand/[0.04] ring-1 ring-brand"
                        : "border-line hover:border-ink/30"
                    }`}
                  >
                    {/* Mini 16:9 Swatch */}
                    <div
                      className="mt-0.5 h-9 w-14 shrink-0 overflow-hidden rounded border border-black/10"
                      style={{ backgroundColor: t.bg }}
                    >
                      <div className="h-1.5 w-full" style={{ backgroundColor: t.accent }} />
                      <div className="p-1.5">
                        <div className="h-1.5 w-8 rounded-sm" style={{ backgroundColor: t.primary }} />
                        <div className="mt-1 flex gap-1">
                          <div className="h-3 w-5 rounded-sm" style={{ backgroundColor: t.surface }} />
                          <div className="h-3 w-5 rounded-sm" style={{ backgroundColor: t.chart_palette[1] || t.accent }} />
                        </div>
                      </div>
                    </div>
                    <div className="min-w-0">
                      <div className="truncate text-xs font-semibold text-ink">{t.name}</div>
                      <div className="mt-0.5 line-clamp-2 text-[11px] leading-snug text-muted">
                        {t.description}
                      </div>
                    </div>
                  </button>
                );
              })}
            </div>

            {/* Language */}
            <div>
              <label className="mb-1.5 block text-xs font-semibold text-ink">Bahasa Output Slide</label>
              <div className="grid grid-cols-3 gap-1.5 rounded-lg border border-line bg-paper p-1">
                {[
                  { id: "auto", label: "Auto (Excel)" },
                  { id: "id", label: "Indonesia" },
                  { id: "en", label: "English" },
                ].map((opt) => (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => onChangeLanguage(opt.id)}
                    className={`rounded-md py-1.5 text-xs font-semibold transition ${
                      language === opt.id
                        ? "bg-white text-ink shadow-sm"
                        : "text-muted hover:text-ink"
                    }`}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
            </div>

            {/* Optional Branding */}
            <div className="border-t border-line pt-4 space-y-3.5">
              <div className="text-xs font-semibold text-ink">
                Branding Perusahaan <span className="font-normal text-muted">(Opsional)</span>
              </div>

              <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                <div>
                  <label htmlFor="company-name" className="mb-1 block text-[11px] font-medium text-muted">
                    Nama Perusahaan / Divisi
                  </label>
                  <input
                    id="company-name"
                    type="text"
                    value={companyName}
                    onChange={(e) => onChangeCompanyName(e.target.value)}
                    placeholder="PT Nusantara Karya"
                    className="w-full rounded-md border border-line bg-paper/50 px-2.5 py-1.5 text-xs text-ink focus:border-brand focus:bg-white focus:outline-none"
                  />
                </div>

                <div>
                  <label htmlFor="accent-color" className="mb-1 block text-[11px] font-medium text-muted">
                    Warna Aksen Kustom
                  </label>
                  <div className="flex items-center gap-2">
                    <input
                      id="accent-color"
                      type="color"
                      value={accentColor || "#C88A1E"}
                      onChange={(e) => onChangeAccentColor(e.target.value)}
                      className="h-8 w-10 cursor-pointer rounded border border-line bg-white p-0.5"
                    />
                    <span className="text-xs font-mono text-muted">
                      {accentColor || "Default tema"}
                    </span>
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
              </div>

              {/* Logo Upload */}
              <div className="flex items-center justify-between rounded-lg border border-line bg-paper/50 px-3 py-2">
                <div className="flex items-center gap-2.5">
                  {logoBase64 ? (
                    <img src={logoBase64} alt="Logo" className="h-7 w-auto max-w-[72px] rounded object-contain" />
                  ) : (
                    <div className="text-xs text-muted">Logo (PNG/JPG)</div>
                  )}
                </div>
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
                    className="rounded-md border border-line bg-white px-2.5 py-1 text-xs font-medium text-ink hover:border-brand"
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

            {/* Submit CTA */}
            <button
              type="button"
              disabled={!file || isLoading}
              onClick={onAnalyze}
              className={`w-full rounded-lg px-4 py-3 text-sm font-semibold text-white transition disabled:cursor-not-allowed disabled:opacity-40 ${
                isPptx ? "bg-accent hover:bg-accent/90" : "bg-brand hover:bg-brand/90"
              }`}
            >
              {isLoading
                ? isPptx
                  ? "Membaca PowerPoint & Menyiapkan Redesign..."
                  : "Menganalisis Excel & Menyusun Outline..."
                : isPptx
                ? "Analisis & Redesign PowerPoint"
                : "Analisis Excel & Susun Outline"}
            </button>
          </div>
        </aside>
      </div>
    </main>
  );
};
