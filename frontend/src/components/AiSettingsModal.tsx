import React, { useState } from "react";
import type { AiModelOption } from "../types";

interface AiSettingsModalProps {
  isOpen: boolean;
  onClose: () => void;
  geminiConfigured: boolean;
  currentModel: string;
  apiKeyMasked: string | null;
  availableModels: AiModelOption[];
  onSave: (apiKey: string, model: string) => Promise<void>;
  onClear: () => Promise<void>;
}

export const AiSettingsModal: React.FC<AiSettingsModalProps> = ({
  isOpen,
  onClose,
  geminiConfigured,
  currentModel,
  apiKeyMasked,
  availableModels,
  onSave,
  onClear,
}) => {
  const [apiKey, setApiKey] = useState("");
  const [model, setModel] = useState(currentModel || "gemini-4-hydrogen");
  const [isSaving, setIsSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [success, setSuccess] = useState<string | null>(null);

  if (!isOpen) return null;

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    setSuccess(null);
    setIsSaving(true);
    try {
      await onSave(apiKey, model);
      setApiKey("");
      setSuccess("Gemini AI berhasil terhubung dan aktif sekarang.");
    } catch (err) {
      setError(err instanceof Error ? err.message : "Gagal menyimpan pengaturan AI.");
    } finally {
      setIsSaving(false);
    }
  };

  const handleDisconnect = async () => {
    setError(null);
    setSuccess(null);
    setIsSaving(true);
    try {
      await onClear();
      setSuccess("API Key dihapus. Aplikasi kembali ke Smart Local Mode.");
    } catch (err) {
      setError(err instanceof Error ? err.message : "Gagal menghapus API Key.");
    } finally {
      setIsSaving(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="ai-settings-title"
    >
      <div className="w-full max-w-lg overflow-hidden rounded-xl border border-line bg-white shadow-xl">
        <div className="flex items-center justify-between border-b border-line bg-paper/70 px-6 py-4">
          <div>
            <h2 id="ai-settings-title" className="font-serif text-lg font-semibold text-ink">
              Pengaturan AI Agent (Google Gemini)
            </h2>
            <p className="mt-0.5 text-xs text-muted">
              Hubungkan Gemini API Key dari akun Google Anda untuk analisis, narasi, dan redesign cerdas.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-md px-2 py-1 text-sm font-medium text-muted hover:bg-paper hover:text-ink"
          >
            Tutup
          </button>
        </div>

        <form onSubmit={handleSubmit} className="space-y-5 p-6">
          {/* Status Saat Ini */}
          <div className="flex items-center justify-between rounded-lg border border-line bg-paper/70 px-4 py-3 text-xs">
            <div className="flex items-center gap-2">
              <span
                className={`h-2.5 w-2.5 rounded-full ${
                  geminiConfigured ? "bg-emerald-600" : "bg-amber-500"
                }`}
              />
              <span className="font-semibold text-ink">
                {geminiConfigured ? `Aktif (${currentModel})` : "Belum terhubung (Smart Local Mode)"}
              </span>
            </div>
            {apiKeyMasked && (
              <span className="font-mono text-[11px] text-muted">{apiKeyMasked}</span>
            )}
          </div>

          {/* Panduan Cepat */}
          <div className="rounded-lg border border-line bg-paper/40 p-3.5 text-xs leading-relaxed text-muted">
            <div className="font-semibold text-ink">Cara mendapatkan API Key gratis dari akun Google Anda:</div>
            <ol className="mt-1.5 list-decimal space-y-1 pl-4">
              <li>
                Buka{" "}
                <a
                  href="https://aistudio.google.com/apikey"
                  target="_blank"
                  rel="noreferrer"
                  className="font-semibold text-brand underline"
                >
                  Google AI Studio (aistudio.google.com/apikey)
                </a>{" "}
                dan login dengan akun Google Anda.
              </li>
              <li>Klik tombol <strong>Create API key</strong> lalu salin kuncinya.</li>
              <li>Tempel kunci tersebut di kolom bawah ini — tersimpan aman hanya di file lokal <code className="font-mono text-[11px]">backend/.env</code>.</li>
            </ol>
          </div>

          {/* Input API Key */}
          <div>
            <label htmlFor="gemini-key-input" className="mb-1.5 block text-xs font-semibold text-ink">
              Gemini API Key
            </label>
            <input
              id="gemini-key-input"
              type="password"
              value={apiKey}
              onChange={(e) => setApiKey(e.target.value)}
              placeholder={
                geminiConfigured
                  ? "Kosongkan jika hanya ingin mengganti model, atau isi key baru..."
                  : "Tempel API Key di sini (contoh: AIzaSy...)"
              }
              className="w-full rounded-lg border border-line bg-paper/50 px-3.5 py-2.5 text-sm font-mono text-ink focus:border-brand focus:bg-white focus:outline-none"
            />
          </div>

          {/* Pilihan Model */}
          <div>
            <label className="mb-1.5 block text-xs font-semibold text-ink">Model Gemini</label>
            <div className="space-y-2">
              {availableModels.map((m) => (
                <label
                  key={m.id}
                  className={`flex cursor-pointer items-start gap-3 rounded-lg border p-3 transition ${
                    model === m.id
                      ? "border-brand bg-brand/[0.04]"
                      : "border-line hover:border-ink/30"
                  }`}
                >
                  <input
                    type="radio"
                    name="gemini-model"
                    value={m.id}
                    checked={model === m.id}
                    onChange={() => setModel(m.id)}
                    className="mt-0.5 accent-brand"
                  />
                  <div>
                    <div className="text-xs font-semibold text-ink">{m.name}</div>
                    <div className="mt-0.5 text-[11px] text-muted">{m.description}</div>
                  </div>
                </label>
              ))}
            </div>
          </div>

          {error && (
            <div className="rounded-lg border border-red-300 bg-red-50 px-3.5 py-2.5 text-xs text-red-900">
              {error}
            </div>
          )}

          {success && (
            <div className="rounded-lg border border-emerald-300 bg-emerald-50 px-3.5 py-2.5 text-xs text-emerald-900">
              {success}
            </div>
          )}

          <div className="flex items-center justify-between gap-3 pt-1">
            {geminiConfigured ? (
              <button
                type="button"
                disabled={isSaving}
                onClick={handleDisconnect}
                className="rounded-lg border border-red-200 px-3.5 py-2 text-xs font-semibold text-red-700 hover:bg-red-50 disabled:opacity-40"
              >
                Lepas API Key
              </button>
            ) : (
              <div />
            )}

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={onClose}
                className="rounded-lg border border-line bg-white px-4 py-2 text-xs font-semibold text-ink hover:bg-paper"
              >
                Batal
              </button>
              <button
                type="submit"
                disabled={isSaving || (!apiKey.trim() && !geminiConfigured)}
                className="rounded-lg bg-brand px-4 py-2 text-xs font-semibold text-white hover:bg-brand/90 disabled:opacity-40"
              >
                {isSaving ? "Memverifikasi & Menyimpan..." : "Simpan & Aktifkan Gemini"}
              </button>
            </div>
          </div>
        </form>
      </div>
    </div>
  );
};
