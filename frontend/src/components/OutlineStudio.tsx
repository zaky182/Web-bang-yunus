import React, { useState } from "react";
import type { ChatMessage, DeckOutline, SheetPreview, SlideSpec, SourceMode, ThemeSpec } from "../types";
import { SlidePreviewCard } from "./SlidePreviewCard";

interface OutlineStudioProps {
  filename: string;
  sourceType: SourceMode;
  sheets: SheetPreview[];
  outline: DeckOutline;
  onChangeOutline: (next: DeckOutline) => void;
  themes: ThemeSpec[];
  selectedThemeId: string;
  onSelectTheme: (id: string) => void;
  accentColor: string;
  chatMessages: ChatMessage[];
  isRevising: boolean;
  onSendRevision: (instruction: string) => void;
  isExporting: boolean;
  onExport: () => void;
  onBackToUpload: () => void;
  error: string | null;
}

const QUICK_REVISIONS = [
  "Ubah chart utama jadi pie/doughnut chart",
  "Buat bahasa insight lebih ringkas dan eksekutif",
  "Tambahkan 1 slide rekomendasi strategis tambahan",
];

export const OutlineStudio: React.FC<OutlineStudioProps> = ({
  filename,
  sourceType,
  sheets,
  outline,
  onChangeOutline,
  themes,
  selectedThemeId,
  onSelectTheme,
  accentColor,
  chatMessages,
  isRevising,
  onSendRevision,
  isExporting,
  onExport,
  onBackToUpload,
  error,
}) => {
  const [revisionInput, setRevisionInput] = useState("");
  const currentTheme = themes.find((t) => t.id === selectedThemeId) || themes[0];

  const handleUpdateSlide = (idx: number, updated: SlideSpec) => {
    const nextSlides = [...outline.slides];
    nextSlides[idx] = updated;
    onChangeOutline({ ...outline, slides: nextSlides });
  };

  const handleMoveSlide = (idx: number, dir: -1 | 1) => {
    const target = idx + dir;
    if (target < 0 || target >= outline.slides.length) return;
    const nextSlides = [...outline.slides];
    const [moved] = nextSlides.splice(idx, 1);
    nextSlides.splice(target, 0, moved);
    onChangeOutline({ ...outline, slides: nextSlides });
  };

  const handleDeleteSlide = (idx: number) => {
    if (outline.slides.length <= 1) return;
    const nextSlides = outline.slides.filter((_, i) => i !== idx);
    onChangeOutline({ ...outline, slides: nextSlides });
  };

  const submitRevision = (e: React.FormEvent) => {
    e.preventDefault();
    if (!revisionInput.trim() || isRevising) return;
    onSendRevision(revisionInput.trim());
    setRevisionInput("");
  };

  return (
    <main className="mx-auto max-w-7xl px-5 py-6 sm:px-8">
      {/* Top Deck Bar */}
      <div className="mb-6 flex flex-col gap-3 rounded-xl border border-line bg-white px-5 py-4 sm:flex-row sm:items-center sm:justify-between">
        <div>
          <div className="flex flex-wrap items-center gap-2">
            <h1 className="font-serif text-xl font-semibold text-ink">{outline.deck_title}</h1>
            <span className="rounded bg-paper px-2 py-0.5 text-xs font-semibold text-muted tabular-nums">
              {outline.slides.length} slide
            </span>
          </div>
          <div className="mt-1 flex flex-wrap items-center gap-2 text-xs text-muted">
            <span className="font-medium text-ink">{filename}</span>
            <span>·</span>
            {sourceType === "pptx" ? (
              <span className="rounded border border-accent/30 bg-accent/10 px-2 py-0.5 text-[11px] font-medium text-accent tabular-nums">
                Redesign dari {sheets.length} slide asli
              </span>
            ) : (
              sheets.map((s) => (
                <span key={s.name} className="rounded border border-line bg-paper/80 px-2 py-0.5 text-[11px] tabular-nums">
                  {s.name} ({s.rows} baris)
                </span>
              ))
            )}
          </div>
        </div>

        <button
          type="button"
          onClick={onBackToUpload}
          className="shrink-0 rounded-lg border border-line bg-paper px-3.5 py-2 text-xs font-semibold text-ink hover:border-brand hover:bg-white"
        >
          {sourceType === "pptx" ? "Ganti File PowerPoint" : "Ganti File Excel"}
        </button>
      </div>

      {error && (
        <div className="mb-5 rounded-lg border border-red-300 bg-red-50 px-4 py-3 text-sm text-red-900">
          {error}
        </div>
      )}

      <div className="grid grid-cols-1 gap-7 lg:grid-cols-12">
        {/* Left: Interactive Slide Outline Deck */}
        <section className="space-y-5 lg:col-span-8">
          {outline.slides.map((slide, idx) => (
            <SlidePreviewCard
              key={slide.id || idx}
              slide={slide}
              index={idx}
              total={outline.slides.length}
              theme={currentTheme}
              accentOverride={accentColor}
              onUpdate={(u) => handleUpdateSlide(idx, u)}
              onMove={(dir) => handleMoveSlide(idx, dir)}
              onDelete={() => handleDeleteSlide(idx)}
            />
          ))}
        </section>

        {/* Right: Sticky Export + AI Revision Chat */}
        <aside className="lg:col-span-4">
          <div className="sticky top-20 space-y-5">
            {/* Export Panel */}
            <div className="rounded-xl border border-line bg-white p-5 space-y-4">
              <div>
                <h2 className="text-sm font-semibold text-ink">Export PowerPoint (.pptx)</h2>
                <p className="mt-0.5 text-xs text-muted">
                  Semua chart di-export sebagai native chart 16:9 yang bisa diedit di PowerPoint.
                </p>
              </div>

              <div>
                <label className="mb-1.5 block text-[11px] font-semibold text-muted">
                  Ganti Tema Live
                </label>
                <div className="flex flex-wrap gap-1.5">
                  {themes.map((t) => (
                    <button
                      key={t.id}
                      type="button"
                      onClick={() => onSelectTheme(t.id)}
                      className={`flex items-center gap-1.5 rounded-md border px-2.5 py-1 text-xs font-medium transition ${
                        t.id === selectedThemeId
                          ? "border-brand bg-brand text-white"
                          : "border-line bg-paper text-ink hover:border-brand"
                      }`}
                    >
                      <span
                        className="h-2.5 w-2.5 rounded-full border border-black/15"
                        style={{ backgroundColor: t.cover_bg }}
                      />
                      {t.name}
                    </button>
                  ))}
                </div>
              </div>

              <button
                type="button"
                disabled={isExporting}
                onClick={onExport}
                className="w-full rounded-lg bg-accent px-4 py-3 text-sm font-semibold text-white transition hover:bg-accent/90 disabled:opacity-50"
              >
                {isExporting ? "Menyusun File .pptx..." : "Download PowerPoint (.pptx)"}
              </button>
            </div>

            {/* Revision Chat Panel */}
            <div className="flex flex-col rounded-xl border border-line bg-white">
              <div className="border-b border-line px-5 py-3.5">
                <h2 className="text-sm font-semibold text-ink">Revisi Outline via Chat</h2>
                <p className="mt-0.5 text-xs text-muted">
                  Minta perubahan struktur, bahasa, atau jenis chart sebelum download.
                </p>
              </div>

              <div className="max-h-72 space-y-3 overflow-y-auto px-5 py-4 text-xs">
                {chatMessages.map((m, i) => (
                  <div
                    key={i}
                    className={`rounded-lg px-3.5 py-2.5 leading-relaxed ${
                      m.role === "user"
                        ? "ml-6 bg-brand text-white"
                        : "mr-4 border border-line bg-paper text-ink"
                    }`}
                  >
                    {m.content}
                  </div>
                ))}
                {isRevising && (
                  <div className="mr-4 rounded-lg border border-line bg-paper px-3.5 py-2.5 text-muted">
                    Sedang menerapkan revisi outline...
                  </div>
                )}
              </div>

              {/* Quick Suggestions */}
              <div className="flex flex-wrap gap-1.5 border-t border-line px-4 py-2.5">
                {QUICK_REVISIONS.map((q) => (
                  <button
                    key={q}
                    type="button"
                    disabled={isRevising}
                    onClick={() => onSendRevision(q)}
                    className="rounded border border-line bg-paper px-2 py-1 text-[11px] text-muted transition hover:border-brand hover:text-ink"
                  >
                    {q}
                  </button>
                ))}
              </div>

              <form onSubmit={submitRevision} className="flex gap-2 border-t border-line p-3.5">
                <input
                  type="text"
                  value={revisionInput}
                  onChange={(e) => setRevisionInput(e.target.value)}
                  placeholder="Contoh: Ubah slide 3 jadi bar chart..."
                  className="flex-1 rounded-lg border border-line bg-paper/60 px-3 py-2 text-xs text-ink focus:border-brand focus:bg-white focus:outline-none"
                />
                <button
                  type="submit"
                  disabled={!revisionInput.trim() || isRevising}
                  className="rounded-lg bg-brand px-3.5 py-2 text-xs font-semibold text-white hover:bg-brand/90 disabled:opacity-40"
                >
                  Kirim
                </button>
              </form>
            </div>
          </div>
        </aside>
      </div>
    </main>
  );
};
