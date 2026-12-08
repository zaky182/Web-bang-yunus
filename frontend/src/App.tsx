import React, { useEffect, useRef, useState } from "react";
import {
  analyzeExcel,
  clearAiSettings,
  exportPptx,
  fetchHealth,
  proDownload,
  proGenerate,
  proRetheme,
  proRevise,
  reviseOutline,
  saveAiSettings,
} from "./api";
import { AiSettingsModal } from "./components/AiSettingsModal";
import { Header } from "./components/Header";
import { OutlineStudio } from "./components/OutlineStudio";
import { ProResultView } from "./components/ProResultView";
import { SimpleProStudio } from "./components/SimpleProStudio";
import type {
  AiModelOption,
  ChatMessage,
  DeckOutline,
  ProSlideSummary,
  SheetPreview,
  SourceMode,
  ThemeSpec,
} from "./types";

const FALLBACK_THEMES: ThemeSpec[] = [
  {
    id: "corporate_raker",
    name: "Corporate Raker",
    description: "Gaya rapat kerja eksekutif: navy-crimson, kartu putih di atas kanvas sejuk.",
    is_dark: false,
    bg: "#F7F8FB",
    surface: "#FFFFFF",
    primary: "#251E52",
    accent: "#C50B22",
    text: "#171236",
    text_muted: "#5E677D",
    border: "#DCE1ED",
    cover_bg: "#171236",
    cover_text: "#FFFFFF",
    chart_palette: ["#251E52", "#C50B22", "#3B6EB5", "#0F8A5F", "#D97706", "#64748B"],
  },
];

type ViewMode = "home" | "pro_result" | "fast_result";

export default function App() {
  const [view, setView] = useState<ViewMode>("home");
  const [backendOnline, setBackendOnline] = useState(true);
  const [geminiConfigured, setGeminiConfigured] = useState(false);
  const [geminiModel, setGeminiModel] = useState<string>("gemini-4-neon");
  const [apiKeyMasked, setApiKeyMasked] = useState<string | null>(null);
  const [availableModels, setAvailableModels] = useState<AiModelOption[]>([
    {
      id: "gemini-4-neon",
      name: "Gemini 4 Neon",
      description: "Kualitas desain & penalaran tertinggi (disarankan untuk Mode Pro).",
    },
    {
      id: "gemini-4-argon",
      name: "Gemini 4 Argon",
      description: "Penalaran analitis mendalam untuk laporan bisnis & keuangan.",
    },
    {
      id: "gemini-4-hydrogen",
      name: "Gemini 4 Hydrogen",
      description: "Cepat dan seimbang untuk generasi rutin.",
    },
    {
      id: "gemini-3.5-flash-lite",
      name: "Gemini 3.5 Flash-Lite",
      description: "Paling ringan, cepat, dan ramah kuota Free tier.",
    },
  ]);
  const [aiModalOpen, setAiModalOpen] = useState(false);
  const [themes, setThemes] = useState<ThemeSpec[]>(FALLBACK_THEMES);

  // Shared Input State
  const [file, setFile] = useState<File | null>(null);
  const [prompt, setPrompt] = useState("");
  const [language, setLanguage] = useState("auto");
  const [selectedThemeId, setSelectedThemeId] = useState("corporate_raker");
  const [accentColor, setAccentColor] = useState("");
  const [companyName, setCompanyName] = useState("");
  const [logoBase64, setLogoBase64] = useState("");

  // Mode Pro State
  const [proSessionId, setProSessionId] = useState("");
  const [proFilename, setProFilename] = useState("");
  const [proSourceType, setProSourceType] = useState<SourceMode>("excel");
  const [proDeckTitle, setProDeckTitle] = useState("");
  const [proModelUsed, setProModelUsed] = useState("gemini-4-neon");
  const [proSlides, setProSlides] = useState<ProSlideSummary[]>([]);
  const [proChat, setProChat] = useState<ChatMessage[]>([]);
  const [isLoadingPro, setIsLoadingPro] = useState(false);
  const [proStage, setProStage] = useState("");
  const [proElapsed, setProElapsed] = useState(0);
  const proAbortRef = useRef<AbortController | null>(null);
  const [isProRevising, setIsProRevising] = useState(false);
  const [isProRetheming, setIsProRetheming] = useState(false);
  const [isProDownloading, setIsProDownloading] = useState(false);

  // Mode Cepat (Template) State
  const [fastSessionId, setFastSessionId] = useState("");
  const [fastFilename, setFastFilename] = useState("");
  const [fastSourceType, setFastSourceType] = useState<SourceMode>("excel");
  const [fastSheets, setFastSheets] = useState<SheetPreview[]>([]);
  const [fastOutline, setFastOutline] = useState<DeckOutline | null>(null);
  const [fastChat, setFastChat] = useState<ChatMessage[]>([]);
  const [isLoadingFast, setIsLoadingFast] = useState(false);
  const [isFastRevising, setIsFastRevising] = useState(false);
  const [isFastExporting, setIsFastExporting] = useState(false);

  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    fetchHealth()
      .then((data) => {
        setBackendOnline(true);
        setGeminiConfigured(data.gemini_configured);
        if (data.gemini_model) setGeminiModel(data.gemini_model);
        setApiKeyMasked(data.api_key_masked || null);
        if (data.available_models?.length) setAvailableModels(data.available_models);
        if (data.themes?.length) setThemes(data.themes);
      })
      .catch(() => setBackendOnline(false));
  }, []);

  const triggerBlobDownload = (blob: Blob, filename: string) => {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  };

  const handleSaveAiSettings = async (apiKey: string, model: string) => {
    const res = await saveAiSettings(apiKey, model);
    setGeminiConfigured(res.gemini_configured);
    setGeminiModel(res.gemini_model);
    setApiKeyMasked(res.api_key_masked);
  };

  const handleClearAiSettings = async () => {
    await clearAiSettings();
    setGeminiConfigured(false);
    setApiKeyMasked(null);
  };

  // --- Mode Pro Handlers ---
  const handleCancelPro = () => {
    proAbortRef.current?.abort();
    proAbortRef.current = null;
    setIsLoadingPro(false);
    setProStage("");
    setProElapsed(0);
  };

  const handleRunPro = async () => {
    if (!file) return;
    setError(null);
    setProStage("Mengunggah & mengekstrak data file...");
    setProElapsed(0);
    setIsLoadingPro(true);
    const controller = new AbortController();
    proAbortRef.current = controller;
    try {
      const res = await proGenerate({
        file,
        prompt,
        language,
        themeId: selectedThemeId,
        accentColor: accentColor || undefined,
        companyName: companyName || undefined,
        logoBase64: logoBase64 || undefined,
        signal: controller.signal,
        onProgress: (stage, elapsed) => {
          setProStage(stage);
          setProElapsed(elapsed);
        },
      });
      setProSessionId(res.session_id);
      setProFilename(res.filename);
      setProSourceType(res.source_type);
      setProDeckTitle(res.deck_title);
      setProModelUsed(res.model_used);
      setProSlides(res.slides);
      setProChat([{ role: "assistant", content: res.assistant_message }]);
      setView("pro_result");
    } catch (err) {
      if (!controller.signal.aborted) {
        setError(err instanceof Error ? err.message : "Mode Pro gagal membuat presentasi.");
      }
    } finally {
      proAbortRef.current = null;
      setIsLoadingPro(false);
    }
  };

  const handleProRevise = async (instruction: string) => {
    if (!proSessionId) return;
    setError(null);
    setProChat((prev) => [...prev, { role: "user", content: instruction }]);
    setIsProRevising(true);
    try {
      const res = await proRevise({
        sessionId: proSessionId,
        instruction,
        themeId: selectedThemeId,
        accentColor: accentColor || undefined,
        companyName: companyName || undefined,
        logoBase64: logoBase64 || undefined,
      });
      setProDeckTitle(res.deck_title);
      setProModelUsed(res.model_used);
      setProSlides(res.slides);
      setProChat((prev) => [...prev, { role: "assistant", content: res.assistant_message }]);
    } catch (err) {
      const msg = err instanceof Error ? err.message : "Revisi Mode Pro gagal.";
      setError(msg);
      setProChat((prev) => [...prev, { role: "assistant", content: msg }]);
    } finally {
      setIsProRevising(false);
    }
  };

  const handleProRetheme = async (nextThemeId: string) => {
    setSelectedThemeId(nextThemeId);
    if (!proSessionId) return;
    setError(null);
    setIsProRetheming(true);
    try {
      const res = await proRetheme({
        sessionId: proSessionId,
        themeId: nextThemeId,
        accentColor: accentColor || undefined,
        companyName: companyName || undefined,
        logoBase64: logoBase64 || undefined,
      });
      setProSlides(res.slides);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Gagal mengganti tema.");
    } finally {
      setIsProRetheming(false);
    }
  };

  const handleProDownload = async () => {
    if (!proSessionId) return;
    setError(null);
    setIsProDownloading(true);
    try {
      const { blob, filename } = await proDownload(proSessionId);
      triggerBlobDownload(blob, filename);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Gagal mengunduh file.");
    } finally {
      setIsProDownloading(false);
    }
  };

  // --- Mode Cepat (Template) Handlers ---
  const handleRunFast = async () => {
    if (!file) return;
    setError(null);
    setIsLoadingFast(true);
    try {
      const res = await analyzeExcel(file, prompt, language);
      setFastSessionId(res.session_id);
      setFastFilename(res.filename);
      setFastSourceType(res.source_type || "excel");
      setFastSheets(res.sheets);
      setFastOutline(res.outline);
      setFastChat([{ role: "assistant", content: res.assistant_message }]);
      setView("fast_result");
    } catch (err) {
      setError(err instanceof Error ? err.message : "Gagal menganalisis file.");
    } finally {
      setIsLoadingFast(false);
    }
  };

  const handleFastRevise = async (instruction: string) => {
    if (!fastOutline || !fastSessionId) return;
    setError(null);
    setFastChat((prev) => [...prev, { role: "user", content: instruction }]);
    setIsFastRevising(true);
    try {
      const res = await reviseOutline(fastSessionId, instruction, fastOutline);
      setFastOutline(res.outline);
      setFastChat((prev) => [...prev, { role: "assistant", content: res.assistant_message }]);
    } catch (err) {
      const msg = err instanceof Error ? err.message : "Gagal merevisi outline.";
      setError(msg);
      setFastChat((prev) => [...prev, { role: "assistant", content: msg }]);
    } finally {
      setIsFastRevising(false);
    }
  };

  const handleFastExport = async () => {
    if (!fastOutline) return;
    setError(null);
    setIsFastExporting(true);
    try {
      const { blob, filename } = await exportPptx({
        sessionId: fastSessionId,
        outline: fastOutline,
        themeId: selectedThemeId,
        accentColor: accentColor || undefined,
        logoBase64: logoBase64 || undefined,
        companyName: companyName || undefined,
      });
      triggerBlobDownload(blob, filename);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Gagal mengunduh PowerPoint.");
    } finally {
      setIsFastExporting(false);
    }
  };

  return (
    <div className="min-h-screen bg-paper text-ink">
      <Header
        geminiConfigured={geminiConfigured}
        geminiModel={geminiModel}
        backendOnline={backendOnline}
        onOpenAiSettings={() => setAiModalOpen(true)}
        onResetHome={() => setView("home")}
      />

      <AiSettingsModal
        isOpen={aiModalOpen}
        onClose={() => setAiModalOpen(false)}
        geminiConfigured={geminiConfigured}
        currentModel={geminiModel}
        apiKeyMasked={apiKeyMasked}
        availableModels={availableModels}
        onSave={handleSaveAiSettings}
        onClear={handleClearAiSettings}
      />

      {view === "pro_result" ? (
        <ProResultView
          filename={proFilename}
          sourceType={proSourceType}
          deckTitle={proDeckTitle}
          modelUsed={proModelUsed}
          slides={proSlides}
          themes={themes}
          selectedThemeId={selectedThemeId}
          onSelectTheme={handleProRetheme}
          isRetheming={isProRetheming}
          chatMessages={proChat}
          isRevising={isProRevising}
          onSendRevision={handleProRevise}
          isDownloading={isProDownloading}
          onDownload={handleProDownload}
          onStartOver={() => {
            setError(null);
            setView("home");
          }}
          error={error}
        />
      ) : view === "fast_result" && fastOutline ? (
        <OutlineStudio
          filename={fastFilename}
          sourceType={fastSourceType}
          sheets={fastSheets}
          outline={fastOutline}
          onChangeOutline={setFastOutline}
          themes={themes}
          selectedThemeId={selectedThemeId}
          onSelectTheme={setSelectedThemeId}
          accentColor={accentColor}
          chatMessages={fastChat}
          isRevising={isFastRevising}
          onSendRevision={handleFastRevise}
          isExporting={isFastExporting}
          onExport={handleFastExport}
          onBackToUpload={() => {
            setError(null);
            setView("home");
          }}
          error={error}
        />
      ) : (
        <SimpleProStudio
          themes={themes}
          selectedThemeId={selectedThemeId}
          onSelectTheme={setSelectedThemeId}
          accentColor={accentColor}
          onChangeAccentColor={setAccentColor}
          companyName={companyName}
          onChangeCompanyName={setCompanyName}
          logoBase64={logoBase64}
          onChangeLogo={setLogoBase64}
          language={language}
          onChangeLanguage={setLanguage}
          prompt={prompt}
          onChangePrompt={setPrompt}
          file={file}
          onSelectFile={setFile}
          isLoadingPro={isLoadingPro}
          proStage={proStage}
          proElapsed={proElapsed}
          onCancelPro={handleCancelPro}
          isLoadingFast={isLoadingFast}
          error={error}
          geminiConfigured={geminiConfigured}
          onOpenAiSettings={() => setAiModalOpen(true)}
          onRunPro={handleRunPro}
          onRunFast={handleRunFast}
        />
      )}
    </div>
  );
}
