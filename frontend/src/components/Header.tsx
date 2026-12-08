import React from "react";

interface HeaderProps {
  geminiConfigured: boolean;
  geminiModel: string | null;
  backendOnline: boolean;
  onOpenAiSettings: () => void;
  onResetHome?: () => void;
}

export const Header: React.FC<HeaderProps> = ({
  geminiConfigured,
  geminiModel,
  backendOnline,
  onOpenAiSettings,
  onResetHome,
}) => {
  return (
    <header className="sticky top-0 z-30 border-b border-line bg-paper/95 backdrop-blur-sm">
      <div className="mx-auto flex max-w-5xl items-center justify-between gap-4 px-5 py-3.5 sm:px-6">
        <button
          type="button"
          onClick={onResetHome}
          className="flex items-center gap-2.5 text-left"
        >
          <div className="flex h-8 w-8 items-center justify-center rounded-md bg-brand text-white">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" aria-hidden="true">
              <rect x="3" y="4" width="18" height="14" rx="2" stroke="currentColor" strokeWidth="1.8" />
              <path d="M8 14V11M12 14V8M16 14V10" stroke="#F59E0B" strokeWidth="2" strokeLinecap="round" />
              <path d="M9 21H15M12 18V21" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
            </svg>
          </div>
          <div>
            <div className="font-serif text-lg font-semibold leading-none tracking-tight text-ink">
              DeckStudio
            </div>
            <div className="mt-0.5 text-[11px] text-muted">Pro AI Presentation Studio</div>
          </div>
        </button>

        <button
          type="button"
          onClick={onOpenAiSettings}
          className="flex items-center gap-2 rounded-lg border border-line bg-white px-3 py-1.5 text-xs font-medium text-ink transition hover:border-brand"
        >
          <span
            className={`h-2 w-2 rounded-full ${
              !backendOnline
                ? "bg-red-500"
                : geminiConfigured
                ? "bg-emerald-600"
                : "bg-amber-500"
            }`}
          />
          <span>
            {!backendOnline
              ? "Backend Offline"
              : geminiConfigured
              ? `Gemini Active (${geminiModel})`
              : "Pasang Gemini API Key"}
          </span>
        </button>
      </div>
    </header>
  );
};
