import React, { useState } from "react";
import type { ChatMessage, ProSlideSummary, SourceMode, ThemeSpec } from "../types";

interface ProResultViewProps {
  filename: string;
  sourceType: SourceMode;
  deckTitle: string;
  modelUsed: string;
  slides: ProSlideSummary[];
  themes: ThemeSpec[];
  selectedThemeId: string;
  onSelectTheme: (id: string) => void;
  isRetheming: boolean;
  chatMessages: ChatMessage[];
  isRevising: boolean;
  onSendRevision: (instruction: string) => void;
  isDownloading: boolean;
  onDownload: () => void;
  onStartOver: () => void;
  error: string | null;
}

const PRO_REVISION_CHIPS = [
  "Tambahkan slide timeline eksekusi 4 bulan dengan badge warna",
  "Ringkas teks di semua slide agar lebih padat dan eksekutif",
  "Ubah grafik utama menjadi kombinasi bar & doughnut chart",
];

export const ProResultView: React.FC<ProResultViewProps> = ({
  filename,
  sourceType,
  deckTitle,
  modelUsed,
  slides,
  themes,
  selectedThemeId,
  onSelectTheme,
  isRetheming,
  chatMessages,
  isRevising,
  onSendRevision,
  isDownloading,
  onDownload,
  onStartOver,
  error,
}) => {
  const [input, setInput] = useState("");
  const currentTheme = themes.find((t) => t.id === selectedThemeId) || themes[0];

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!input.trim() || isRevising) return;
    onSendRevision(input.trim());
    setInput("");
  };

  return (
    <main className="mx-auto max-w-6xl px-5 py-7 sm:px-6">
      {/* Top Action Header */}
      <div className="mb-6 flex flex-col gap-4 rounded-2xl border border-line bg-white p-5 sm:flex-row sm:items-center sm:justify-between">
        <div>
          <div className="flex flex-wrap items-center gap-2">
            <span className="rounded bg-brand px-2 py-0.5 text-[11px] font-semibold text-white">
              Mode Pro · {modelUsed}
            </span>
            <span className="rounded bg-paper px-2 py-0.5 text-[11px] font-semibold text-muted tabular-nums">
              {slides.length} slide
            </span>
            <span className="text-xs text-muted">
              {sourceType === "pptx" ? "Redesign dari" : "Sumber:"} <strong className="text-ink">{filename}</strong>
            </span>
          </div>
          <h1 className="mt-1.5 font-serif text-2xl font-semibold text-ink">{deckTitle}</h1>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <button
            type="button"
            onClick={onStartOver}
            className="rounded-xl border border-line bg-paper px-3.5 py-2.5 text-xs font-semibold text-ink hover:border-brand hover:bg-white"
          >
            Buat Baru
          </button>
          <button
            type="button"
            disabled={isDownloading || isRevising || isRetheming}
            onClick={onDownload}
            className="rounded-xl bg-accent px-5 py-2.5 text-sm font-semibold text-white transition hover:bg-accent/90 disabled:opacity-45"
          >
            {isDownloading ? "Mengunduh..." : "Download PowerPoint (.pptx)"}
          </button>
        </div>
      </div>

      {error && (
        <div className="mb-5 rounded-xl border border-red-300 bg-red-50 px-4 py-3 text-sm text-red-900">
          {error}
        </div>
      )}

      {/* Instant Theme Switcher Bar */}
      <div className="mb-6 flex flex-wrap items-center justify-between gap-3 rounded-xl border border-line bg-white px-4 py-3">
        <div className="text-xs font-semibold text-ink">
          Ganti Tema Instan <span className="font-normal text-muted">(re-render &lt;1 detik tanpa ulang AI)</span>
        </div>
        <div className="flex flex-wrap items-center gap-1.5">
          {themes.map((t) => (
            <button
              key={t.id}
              type="button"
              disabled={isRetheming || isRevising}
              onClick={() => onSelectTheme(t.id)}
              className={`flex items-center gap-1.5 rounded-lg border px-2.5 py-1 text-xs font-medium transition ${
                t.id === selectedThemeId
                  ? "border-brand bg-brand text-white"
                  : "border-line bg-paper text-ink hover:border-brand"
              }`}
            >
              <span
                className="h-2.5 w-2.5 rounded-full border border-white/40"
                style={{ backgroundColor: t.accent }}
              />
              {t.name}
            </button>
          ))}
        </div>
      </div>

      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
        {/* Left: Clean Generated Slide Cards */}
        <section className="space-y-3 lg:col-span-7">
          {slides.map((s) => (
            <article
              key={s.slide_number}
              className="overflow-hidden rounded-xl border border-line bg-white transition hover:border-brand/40"
            >
              <div className="flex items-stretch">
                <div
                  className="flex w-12 shrink-0 flex-col items-center justify-center text-xs font-bold tabular-nums text-white"
                  style={{
                    backgroundColor:
                      s.slide_number === 1 || s.slide_number === slides.length
                        ? currentTheme.cover_bg
                        : currentTheme.primary,
                  }}
                >
                  {String(s.slide_number).padStart(2, "0")}
                </div>
                <div className="min-w-0 flex-1 p-4">
                  <div className="flex flex-wrap items-start justify-between gap-2">
                    <div className="min-w-0">
                      <h2 className="truncate text-sm font-bold text-ink">{s.title}</h2>
                      {s.subtitle && (
                        <p className="mt-0.5 line-clamp-1 text-xs text-muted">{s.subtitle}</p>
                      )}
                    </div>
                    <div className="flex shrink-0 items-center gap-1.5 text-[11px]">
                      {s.chart_count > 0 && (
                        <span className="rounded bg-brand/10 px-2 py-0.5 font-semibold text-brand tabular-nums">
                          {s.chart_count} Chart
                        </span>
                      )}
                      {s.table_count > 0 && (
                        <span className="rounded bg-emerald-50 px-2 py-0.5 font-semibold text-emerald-800 tabular-nums">
                          {s.table_count} Tabel
                        </span>
                      )}
                    </div>
                  </div>
                  {s.bullets.length > 0 && (
                    <ul className="mt-2.5 space-y-1 border-t border-line/70 pt-2 text-xs text-muted">
                      {s.bullets.slice(0, 3).map((b, bi) => (
                        <li key={bi} className="line-clamp-1">
                          • {b}
                        </li>
                      ))}
                    </ul>
                  )}
                </div>
              </div>
            </article>
          ))}
        </section>

        {/* Right: Sticky Mode Pro Revision Chat */}
        <aside className="lg:col-span-5">
          <div className="sticky top-20 flex flex-col rounded-2xl border border-line bg-white">
            <div className="border-b border-line px-5 py-4">
              <h2 className="text-sm font-semibold text-ink">Revisi Kustom via Chat (Mode Pro)</h2>
              <p className="mt-0.5 text-xs text-muted">
                Gemini 4 Neon akan langsung mengedit kode desain slide dan membangun ulang .pptx Anda.
              </p>
            </div>

            <div className="max-h-80 space-y-3 overflow-y-auto px-5 py-4 text-xs">
              {chatMessages.map((m, idx) => (
                <div
                  key={idx}
                  className={`rounded-xl px-3.5 py-2.5 leading-relaxed ${
                    m.role === "user"
                      ? "ml-6 bg-brand text-white"
                      : "mr-4 border border-line bg-paper text-ink"
                  }`}
                >
                  {m.content}
                </div>
              ))}
              {isRevising && (
                <div className="mr-4 rounded-xl border border-brand/20 bg-brand/[0.04] px-3.5 py-2.5 text-ink">
                  Gemini 4 Neon sedang memodifikasi kode desain slide &amp; memvalidasi .pptx...
                </div>
              )}
            </div>

            <div className="flex flex-wrap gap-1.5 border-t border-line px-4 py-2.5">
              {PRO_REVISION_CHIPS.map((chip) => (
                <button
                  key={chip}
                  type="button"
                  disabled={isRevising}
                  onClick={() => onSendRevision(chip)}
                  className="rounded-md border border-line bg-paper px-2 py-1 text-[11px] text-muted transition hover:border-brand hover:text-ink"
                >
                  {chip}
                </button>
              ))}
            </div>

            <form onSubmit={handleSubmit} className="flex gap-2 border-t border-line p-3.5">
              <input
                type="text"
                value={input}
                disabled={isRevising}
                onChange={(e) => setInput(e.target.value)}
                placeholder="Minta perubahan layout, chart, atau narasi..."
                className="flex-1 rounded-xl border border-line bg-paper/60 px-3 py-2 text-xs text-ink focus:border-brand focus:bg-white focus:outline-none"
              />
              <button
                type="submit"
                disabled={!input.trim() || isRevising}
                className="rounded-xl bg-brand px-4 py-2 text-xs font-semibold text-white hover:bg-brand/90 disabled:opacity-40"
              >
                Kirim
              </button>
            </form>
          </div>
        </aside>
      </div>
    </main>
  );
};
