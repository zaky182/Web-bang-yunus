import type {
  AnalyzeResponse,
  DeckOutline,
  HealthResponse,
  ProGenerateResponse,
  ProSlideSummary,
  ReviseResponse,
} from "./types";

export async function fetchHealth(): Promise<HealthResponse> {
  const res = await fetch("/api/health");
  if (!res.ok) {
    throw new Error("Tidak dapat terhubung ke server backend.");
  }
  return res.json();
}

export async function saveAiSettings(apiKey: string, model: string): Promise<{
  status: string;
  message: string;
  gemini_configured: boolean;
  gemini_model: string;
  api_key_masked: string | null;
}> {
  const res = await fetch("/api/settings/ai", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      api_key: apiKey || null,
      model,
      verify: true,
    }),
  });
  if (!res.ok) {
    const err = await res.json().catch(() => ({ detail: "Gagal memverifikasi Gemini API Key." }));
    throw new Error(err.detail || "Gagal memverifikasi Gemini API Key.");
  }
  return res.json();
}

export async function clearAiSettings(): Promise<void> {
  const res = await fetch("/api/settings/ai", { method: "DELETE" });
  if (!res.ok) {
    throw new Error("Gagal menghapus API Key.");
  }
}

export async function analyzeExcel(
  file: File,
  prompt: string,
  language: string
): Promise<AnalyzeResponse> {
  const form = new FormData();
  form.append("file", file);
  form.append("prompt", prompt);
  form.append("language", language);

  const res = await fetch("/api/analyze", {
    method: "POST",
    body: form,
  });

  if (!res.ok) {
    const err = await res.json().catch(() => ({ detail: "Gagal menganalisis Excel." }));
    throw new Error(err.detail || "Gagal menganalisis Excel.");
  }
  return res.json();
}

export async function reviseOutline(
  sessionId: string,
  instruction: string,
  currentOutline: DeckOutline
): Promise<ReviseResponse> {
  const res = await fetch("/api/revise", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      session_id: sessionId,
      instruction,
      current_outline: currentOutline,
    }),
  });

  if (!res.ok) {
    const err = await res.json().catch(() => ({ detail: "Gagal merevisi outline." }));
    throw new Error(err.detail || "Gagal merevisi outline.");
  }
  return res.json();
}

export async function exportPptx(params: {
  sessionId?: string;
  outline: DeckOutline;
  themeId: string;
  accentColor?: string;
  logoBase64?: string;
  companyName?: string;
}): Promise<{ blob: Blob; filename: string }> {
  const res = await fetch("/api/export", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      session_id: params.sessionId,
      outline: params.outline,
      theme_id: params.themeId,
      accent_color: params.accentColor || null,
      logo_base64: params.logoBase64 || null,
      company_name: params.companyName || null,
    }),
  });

  if (!res.ok) {
    const err = await res.json().catch(() => ({ detail: "Gagal membuat file PowerPoint." }));
    throw new Error(err.detail || "Gagal membuat file PowerPoint.");
  }

  const disposition = res.headers.get("Content-Disposition") || "";
  const match = disposition.match(/filename="?([^"]+)"?/i);
  const filename = match ? match[1] : "Presentasi.pptx";
  const blob = await res.blob();
  return { blob, filename };
}

export async function proGenerate(params: {
  file: File;
  prompt: string;
  language: string;
  themeId: string;
  accentColor?: string;
  companyName?: string;
  logoBase64?: string;
}): Promise<ProGenerateResponse> {
  const form = new FormData();
  form.append("file", params.file);
  form.append("prompt", params.prompt);
  form.append("language", params.language);
  form.append("theme_id", params.themeId);
  form.append("accent_color", params.accentColor || "");
  form.append("company_name", params.companyName || "");
  form.append("logo_base64", params.logoBase64 || "");

  const res = await fetch("/api/pro/generate", {
    method: "POST",
    body: form,
  });
  if (!res.ok) {
    const err = await res.json().catch(() => ({ detail: "Mode Pro gagal menyusun presentasi." }));
    throw new Error(err.detail || "Mode Pro gagal menyusun presentasi.");
  }
  return res.json();
}

export async function proRevise(params: {
  sessionId: string;
  instruction: string;
  themeId: string;
  accentColor?: string;
  companyName?: string;
  logoBase64?: string;
}): Promise<{
  deck_title: string;
  model_used: string;
  slides: ProSlideSummary[];
  assistant_message: string;
}> {
  const res = await fetch("/api/pro/revise", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      session_id: params.sessionId,
      instruction: params.instruction,
      theme_id: params.themeId,
      accent_color: params.accentColor || null,
      company_name: params.companyName || null,
      logo_base64: params.logoBase64 || null,
    }),
  });
  if (!res.ok) {
    const err = await res.json().catch(() => ({ detail: "Gagal merevisi slide Mode Pro." }));
    throw new Error(err.detail || "Gagal merevisi slide Mode Pro.");
  }
  return res.json();
}

export async function proRetheme(params: {
  sessionId: string;
  themeId: string;
  accentColor?: string;
  companyName?: string;
  logoBase64?: string;
}): Promise<{ status: string; slides: ProSlideSummary[] }> {
  const res = await fetch("/api/pro/retheme", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      session_id: params.sessionId,
      theme_id: params.themeId,
      accent_color: params.accentColor || null,
      company_name: params.companyName || null,
      logo_base64: params.logoBase64 || null,
    }),
  });
  if (!res.ok) {
    const err = await res.json().catch(() => ({ detail: "Gagal mengganti tema." }));
    throw new Error(err.detail || "Gagal mengganti tema.");
  }
  return res.json();
}

export async function proDownload(sessionId: string): Promise<{ blob: Blob; filename: string }> {
  const res = await fetch(`/api/pro/download/${encodeURIComponent(sessionId)}`);
  if (!res.ok) {
    const err = await res.json().catch(() => ({ detail: "Gagal mengunduh file .pptx." }));
    throw new Error(err.detail || "Gagal mengunduh file .pptx.");
  }
  const disposition = res.headers.get("Content-Disposition") || "";
  const match = disposition.match(/filename="?([^"]+)"?/i);
  const filename = match ? match[1] : "Presentasi_Pro.pptx";
  const blob = await res.blob();
  return { blob, filename };
}
