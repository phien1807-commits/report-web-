"use client";

import React, { useState, useEffect, useRef, useCallback } from "react";
import {
  KeyRound,
  Eye,
  EyeOff,
  RefreshCw,
  UploadCloud,
  FileAudio,
  FileText,
  Users,
  SlidersHorizontal,
  Sparkles,
  CheckCircle2,
  AlertCircle,
  Download,
  Trash2,
  UserCheck,
  Wand2,
  ShieldCheck,
  FileCheck2,
  Info,
  Loader2,
  Edit3,
  FileDown,
  Settings,
  Languages,
  Plus,
  Table2,
  ListChecks,
  X,
  Check,
  Cpu,
} from "lucide-react";
import { saveAs } from "file-saver";
import {
  analyzeDocxStructure,
  generateSmartDocx,
  createCompanyAdaptiveSampleDocx,
  createSampleMeetingTemplateDocx,
  AttendeeRow,
  ActionItemRow,
  DocxStructureAnalysis,
  ADAPTIVE_DEFAULT_SECTIONS,
} from "@/lib/docx-utils";
import {
  fetchProviderModelsClient,
  analyzeAudioClient,
  type ProviderId,
  type ModelOption,
} from "@/lib/ai-client";

interface SpeakerItem {
  id: string;
  label: string;
  appliedLabel: string;
  evidence: string;
}

type DetailLevel = "concise" | "standard" | "detailed";
type OutputLanguage = "vi" | "vi-zh" | "zh";

const PROVIDERS: { id: ProviderId; label: string; badge: string }[] = [
  {
    id: "gemini",
    label: "Google Gemini (Khuyên dùng - Nghe trực tiếp audio)",
    badge: "Direct Audio 2GB",
  },
  {
    id: "openai",
    label: "OpenAI (GPT-4o / o3)",
    badge: "Whisper + GPT",
  },
  {
    id: "anthropic",
    label: "Anthropic (Claude 3.7 / 4)",
    badge: "Claude Sonnet",
  },
  {
    id: "openrouter",
    label: "OpenRouter (Multi-Model)",
    badge: "OpenRouter",
  },
];

const DEFAULT_PROVIDER_MODELS: Record<ProviderId, ModelOption[]> = {
  gemini: [
    {
      id: "gemini-flash-latest",
      name: "Gemini Flash Latest (gemini-flash-latest - Mặc định)",
      provider: "gemini",
    },
    {
      id: "gemini-2.5-flash",
      name: "Gemini 2.5 Flash (gemini-2.5-flash)",
      provider: "gemini",
    },
    {
      id: "gemini-2.5-pro",
      name: "Gemini 2.5 Pro (gemini-2.5-pro)",
      provider: "gemini",
    },
    {
      id: "gemini-2.0-flash",
      name: "Gemini 2.0 Flash (gemini-2.0-flash)",
      provider: "gemini",
    },
  ],
  openai: [
    { id: "gpt-4o", name: "GPT-4o (Chuẩn đa ngôn ngữ)", provider: "openai" },
    { id: "gpt-4o-mini", name: "GPT-4o Mini (Nhanh)", provider: "openai" },
    { id: "o3-mini", name: "OpenAI o3-mini (Reasoning)", provider: "openai" },
  ],
  anthropic: [
    {
      id: "claude-3-7-sonnet-latest",
      name: "Claude 3.7 Sonnet (claude-3-7-sonnet-latest)",
      provider: "anthropic",
    },
    {
      id: "claude-sonnet-4-20250514",
      name: "Claude Sonnet 4 (claude-sonnet-4-20250514)",
      provider: "anthropic",
    },
    {
      id: "claude-3-5-sonnet-latest",
      name: "Claude 3.5 Sonnet (claude-3-5-sonnet-latest)",
      provider: "anthropic",
    },
  ],
  openrouter: [
    {
      id: "google/gemini-2.5-flash",
      name: "Google: Gemini 2.5 Flash (OpenRouter)",
      provider: "openrouter",
    },
    {
      id: "anthropic/claude-3.7-sonnet",
      name: "Anthropic: Claude 3.7 Sonnet (OpenRouter)",
      provider: "openrouter",
    },
    {
      id: "openai/gpt-4o",
      name: "OpenAI: GPT-4o (OpenRouter)",
      provider: "openrouter",
    },
    {
      id: "deepseek/deepseek-chat",
      name: "DeepSeek V3 (Tối ưu Tiếng Trung / Việt)",
      provider: "openrouter",
    },
  ],
};

const ALLOWED_AUDIO_EXTENSIONS = [".mp3", ".m4a", ".wav", ".ogg", ".mp4"];

const STORAGE_KEYS = {
  API_KEYS_MAP: "smart_minutes_api_keys_v2",
  SELECTED_PROVIDER: "smart_minutes_selected_provider",
  SELECTED_MODEL: "smart_minutes_selected_model",
  PROVIDER_MODELS: "smart_minutes_provider_models_v2",
  CONTEXT_NOTES: "smart_minutes_context_notes",
  DETAIL_LEVEL: "smart_minutes_detail_level",
  OUTPUT_LANGUAGE: "smart_minutes_output_language",
};

function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  const kb = bytes / 1024;
  if (kb < 1024) return `${kb.toFixed(1)} KB`;
  const mb = kb / 1024;
  if (mb < 1024) return `${mb.toFixed(2)} MB`;
  const gb = mb / 1024;
  return `${gb.toFixed(2)} GB`;
}

function AutoResizeTextarea({
  value,
  onChange,
  placeholder,
  id,
}: {
  value: string;
  onChange: (val: string) => void;
  placeholder?: string;
  id?: string;
}) {
  const textareaRef = useRef<HTMLTextAreaElement | null>(null);

  const adjustHeight = useCallback(() => {
    const el = textareaRef.current;
    if (!el) return;
    el.style.height = "auto";
    el.style.height = `${Math.max(92, el.scrollHeight + 4)}px`;
  }, []);

  useEffect(() => {
    adjustHeight();
  }, [value, adjustHeight]);

  return (
    <textarea
      id={id}
      ref={textareaRef}
      value={value}
      onChange={(e) => onChange(e.target.value)}
      placeholder={placeholder}
      rows={3}
      className="w-full resize-none overflow-hidden rounded-lg border border-slate-200 bg-white px-3.5 py-2.5 text-sm leading-relaxed text-slate-800 shadow-sm transition focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-500/20"
    />
  );
}

export default function HomePage() {
  // Multi-provider & API keys state
  const [selectedProvider, setSelectedProvider] = useState<ProviderId>("gemini");
  const [selectedModel, setSelectedModel] = useState<string>("gemini-flash-latest");
  const [providerModels, setProviderModels] = useState<
    Record<ProviderId, ModelOption[]>
  >(DEFAULT_PROVIDER_MODELS);

  const [apiKeys, setApiKeys] = useState<Record<ProviderId, string>>({
    gemini: "",
    openai: "",
    anthropic: "",
    openrouter: "",
  });
  const [serverConfigured, setServerConfigured] = useState<Record<ProviderId, boolean>>({
    gemini: false,
    openai: false,
    anthropic: false,
    openrouter: false,
  });
  const [showKeyModal, setShowKeyModal] = useState<boolean>(false);
  const [visibleKeyFields, setVisibleKeyFields] = useState<Record<ProviderId, boolean>>({
    gemini: false,
    openai: false,
    anthropic: false,
    openrouter: false,
  });
  const [isSavingKeys, setIsSavingKeys] = useState<boolean>(false);

  const [isRefreshingModels, setIsRefreshingModels] = useState<boolean>(false);
  const [modelStatusMsg, setModelStatusMsg] = useState<{
    type: "success" | "error";
    text: string;
  } | null>(null);
  const [isHydrated, setIsHydrated] = useState<boolean>(false);

  // Input Zones state
  // Zone 1: Audio file (up to 2GB / 8-9 hours)
  const [audioFile, setAudioFile] = useState<File | null>(null);
  const [audioPreviewUrl, setAudioPreviewUrl] = useState<string | null>(null);
  const [isDraggingAudio, setIsDraggingAudio] = useState<boolean>(false);
  const audioInputRef = useRef<HTMLInputElement | null>(null);

  // Zone 2: Word (.docx) file & Smart Structure Analysis
  const [docxFile, setDocxFile] = useState<File | null>(null);
  const [docxBuffer, setDocxBuffer] = useState<ArrayBuffer | null>(null);
  const [docxStructure, setDocxStructure] = useState<DocxStructureAnalysis | null>(null);
  const [isDraggingDocx, setIsDraggingDocx] = useState<boolean>(false);
  const docxInputRef = useRef<HTMLInputElement | null>(null);

  // Zone 3: Personnel Context & Notes
  const [contextNotes, setContextNotes] = useState<string>("");

  // Zone 4: Detail Level & Output Language (Bilingual Vi-Zh default)
  const [detailLevel, setDetailLevel] = useState<DetailLevel>("standard");
  const [outputLanguage, setOutputLanguage] = useState<OutputLanguage>("vi-zh");

  // 3-Stage Analysis Progress State
  const [isAnalyzing, setIsAnalyzing] = useState<boolean>(false);
  const [currentStage, setCurrentStage] = useState<1 | 2 | 3>(1);
  const [uploadPercent, setUploadPercent] = useState<number>(0);
  const [analysisStepText, setAnalysisStepText] = useState<string>("");
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [successMessage, setSuccessMessage] = useState<string | null>(null);

  // Results & Preview/Edit State
  const [hasResult, setHasResult] = useState<boolean>(false);
  const [speakers, setSpeakers] = useState<SpeakerItem[]>([]);
  const [attendees, setAttendees] = useState<AttendeeRow[]>([]);
  const [actionItems, setActionItems] = useState<ActionItemRow[]>([]);
  const [fields, setFields] = useState<Record<string, string>>({});
  const [lastReplaceNotice, setLastReplaceNotice] = useState<string | null>(null);

  // Snapshot ref for safe real-time speaker rename batch replacement across fields + tables
  const speakerEditSnapshotRef = useRef<{
    speakerId: string;
    sourceLabel: string;
    baseFields: Record<string, string>;
    baseAttendees: AttendeeRow[];
    baseActionItems: ActionItemRow[];
  } | null>(null);

  const resultsSectionRef = useRef<HTMLDivElement | null>(null);

  // 1. Load saved settings from localStorage AND fetch .env.local keys from Backend on mount
  useEffect(() => {
    let localKeys: Record<ProviderId, string> = {
      gemini: "",
      openai: "",
      anthropic: "",
      openrouter: "",
    };

    try {
      const legacyKey = localStorage.getItem("smart_minutes_gemini_api_key") || "";
      const savedKeysJson = localStorage.getItem(STORAGE_KEYS.API_KEYS_MAP);
      if (savedKeysJson) {
        const parsed = JSON.parse(savedKeysJson);
        localKeys = {
          gemini: parsed.gemini || legacyKey || "",
          openai: parsed.openai || "",
          anthropic: parsed.anthropic || "",
          openrouter: parsed.openrouter || "",
        };
      } else if (legacyKey) {
        localKeys.gemini = legacyKey;
      }
      setApiKeys(localKeys);

      const savedProv = localStorage.getItem(
        STORAGE_KEYS.SELECTED_PROVIDER
      ) as ProviderId | null;
      if (savedProv && ["gemini", "openai", "anthropic", "openrouter"].includes(savedProv)) {
        setSelectedProvider(savedProv);
      }

      const savedModel = localStorage.getItem(STORAGE_KEYS.SELECTED_MODEL);
      if (savedModel) setSelectedModel(savedModel);

      const savedModelsMap = localStorage.getItem(STORAGE_KEYS.PROVIDER_MODELS);
      if (savedModelsMap) {
        const parsedMap = JSON.parse(savedModelsMap);
        if (parsedMap && typeof parsedMap === "object") {
          setProviderModels((prev) => ({ ...prev, ...parsedMap }));
        }
      }

      const savedNotes = localStorage.getItem(STORAGE_KEYS.CONTEXT_NOTES);
      if (savedNotes) setContextNotes(savedNotes);

      const savedDetail = localStorage.getItem(
        STORAGE_KEYS.DETAIL_LEVEL
      ) as DetailLevel | null;
      if (savedDetail && ["concise", "standard", "detailed"].includes(savedDetail)) {
        setDetailLevel(savedDetail);
      }

      const savedLang = localStorage.getItem(
        STORAGE_KEYS.OUTPUT_LANGUAGE
      ) as OutputLanguage | null;
      if (savedLang && ["vi", "vi-zh", "zh"].includes(savedLang)) {
        setOutputLanguage(savedLang);
      }
    } catch (e) {
      console.warn("Could not read from localStorage:", e);
    } finally {
      setIsHydrated(true);
    }
  }, []);

  // Auto-load the adaptive company sample .docx on first visit so user can test immediately
  useEffect(() => {
    if (!isHydrated || docxFile) return;
    try {
      const sample = createCompanyAdaptiveSampleDocx();
      const virtualFile = new File([sample.blob], sample.fileName, {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      });
      const struct = analyzeDocxStructure(sample.arrayBuffer);
      setDocxFile(virtualFile);
      setDocxBuffer(sample.arrayBuffer);
      setDocxStructure(struct);
    } catch {
      // Ignore
    }
  }, [isHydrated, docxFile]);

  // Sync state changes to localStorage
  useEffect(() => {
    if (!isHydrated) return;
    try {
      localStorage.setItem(STORAGE_KEYS.API_KEYS_MAP, JSON.stringify(apiKeys));
    } catch {
      // Ignore
    }
  }, [apiKeys, isHydrated]);

  useEffect(() => {
    if (!isHydrated) return;
    try {
      localStorage.setItem(STORAGE_KEYS.SELECTED_PROVIDER, selectedProvider);
    } catch {
      // Ignore
    }
  }, [selectedProvider, isHydrated]);

  useEffect(() => {
    if (!isHydrated) return;
    try {
      localStorage.setItem(STORAGE_KEYS.SELECTED_MODEL, selectedModel);
    } catch {
      // Ignore
    }
  }, [selectedModel, isHydrated]);

  useEffect(() => {
    if (!isHydrated) return;
    try {
      localStorage.setItem(STORAGE_KEYS.PROVIDER_MODELS, JSON.stringify(providerModels));
    } catch {
      // Ignore
    }
  }, [providerModels, isHydrated]);

  useEffect(() => {
    if (!isHydrated) return;
    try {
      localStorage.setItem(STORAGE_KEYS.CONTEXT_NOTES, contextNotes);
    } catch {
      // Ignore
    }
  }, [contextNotes, isHydrated]);

  useEffect(() => {
    if (!isHydrated) return;
    try {
      localStorage.setItem(STORAGE_KEYS.DETAIL_LEVEL, detailLevel);
    } catch {
      // Ignore
    }
  }, [detailLevel, isHydrated]);

  useEffect(() => {
    if (!isHydrated) return;
    try {
      localStorage.setItem(STORAGE_KEYS.OUTPUT_LANGUAGE, outputLanguage);
    } catch {
      // Ignore
    }
  }, [outputLanguage, isHydrated]);

  useEffect(() => {
    return () => {
      if (audioPreviewUrl) URL.revokeObjectURL(audioPreviewUrl);
    };
  }, [audioPreviewUrl]);

  // Handle switching Provider -> Select default model of that provider
  const handleProviderChange = (newProv: ProviderId) => {
    setSelectedProvider(newProv);
    const list = providerModels[newProv] || DEFAULT_PROVIDER_MODELS[newProv];
    if (list && list.length > 0) {
      setSelectedModel(list[0].id);
    }
  };

  // Save API Keys directly to browser localStorage (100% Client-side)
  const handleSaveApiKeysModal = () => {
    setIsSavingKeys(true);
    setModelStatusMsg(null);
    try {
      localStorage.setItem(STORAGE_KEYS.API_KEYS_MAP, JSON.stringify(apiKeys));
      setServerConfigured({
        gemini: Boolean(apiKeys.gemini?.trim()),
        openai: Boolean(apiKeys.openai?.trim()),
        anthropic: Boolean(apiKeys.anthropic?.trim()),
        openrouter: Boolean(apiKeys.openrouter?.trim()),
      });
      setModelStatusMsg({
        type: "success",
        text: "Đã lưu API Keys an toàn vào trình duyệt (localStorage)! Dữ liệu chỉ lưu trên máy của bạn.",
      });
      setShowKeyModal(false);
    } catch {
      setModelStatusMsg({
        type: "error",
        text: "Không thể lưu vào localStorage của trình duyệt.",
      });
    } finally {
      setIsSavingKeys(false);
    }
  };

  // Refresh Model List directly in browser for currently selected Provider
  const handleRefreshModels = async () => {
    setModelStatusMsg(null);
    setIsRefreshingModels(true);
    try {
      const fetched = await fetchProviderModelsClient(
        selectedProvider,
        apiKeys[selectedProvider] || ""
      );

      if (Array.isArray(fetched) && fetched.length > 0) {
        setProviderModels((prev) => ({
          ...prev,
          [selectedProvider]: fetched,
        }));
        const exists = fetched.some((m: ModelOption) => m.id === selectedModel);
        if (!exists) {
          setSelectedModel(fetched[0].id);
        }
        setModelStatusMsg({
          type: "success",
          text: `Đã tải thành công ${fetched.length} model mới nhất cho ${selectedProvider.toUpperCase()}.`,
        });
      }
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : "Lỗi khi tải danh sách Model.";
      setModelStatusMsg({ type: "error", text: msg });
    } finally {
      setIsRefreshingModels(false);
    }
  };

  // Select Audio File (Supports up to 2GB / 8-9 hours)
  const handleAudioSelect = (file: File | null) => {
    setErrorMessage(null);
    if (!file) return;

    const ext = "." + (file.name.split(".").pop()?.toLowerCase() || "");
    if (!ALLOWED_AUDIO_EXTENSIONS.includes(ext)) {
      setErrorMessage(
        `Định dạng file ghi âm "${ext}" không hợp lệ. Vui lòng chọn: ${ALLOWED_AUDIO_EXTENSIONS.join(", ")}.`
      );
      return;
    }

    const maxBytes = 2 * 1024 * 1024 * 1024; // 2GB
    if (file.size > maxBytes) {
      setErrorMessage("Dung lượng file vượt quá giới hạn tối đa 2GB.");
      return;
    }

    if (audioPreviewUrl) URL.revokeObjectURL(audioPreviewUrl);
    setAudioFile(file);
    setAudioPreviewUrl(URL.createObjectURL(file));
  };

  // Select Word (.docx) File (Works with ANY company .docx with or without {{...}})
  const handleDocxSelect = async (file: File | null) => {
    setErrorMessage(null);
    if (!file) return;

    const ext = "." + (file.name.split(".").pop()?.toLowerCase() || "");
    if (ext !== ".docx") {
      setErrorMessage(
        `File mẫu phải có định dạng Word (.docx). Định dạng bạn vừa chọn là "${ext}".`
      );
      return;
    }

    try {
      const buffer = await file.arrayBuffer();
      const struct = analyzeDocxStructure(buffer);
      setDocxFile(file);
      setDocxBuffer(buffer);
      setDocxStructure(struct);
    } catch (err: unknown) {
      const msg =
        err instanceof Error ? err.message : "Không thể đọc cấu trúc file Word (.docx).";
      setErrorMessage(msg);
      setDocxFile(null);
      setDocxBuffer(null);
      setDocxStructure(null);
    }
  };

  // Load Sample Company Adaptive .docx (without {{...}} tags) or Template .docx (with {{...}} tags)
  const handleUseBuiltInDocx = (
    type: "company-adaptive" | "tag-template",
    alsoDownload = false
  ) => {
    setErrorMessage(null);
    try {
      const sample =
        type === "company-adaptive"
          ? createCompanyAdaptiveSampleDocx()
          : createSampleMeetingTemplateDocx();

      const virtualFile = new File([sample.blob], sample.fileName, {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      });
      const struct = analyzeDocxStructure(sample.arrayBuffer);
      setDocxFile(virtualFile);
      setDocxBuffer(sample.arrayBuffer);
      setDocxStructure(struct);

      if (!contextNotes.trim()) {
        setContextNotes(
          "Ngày họp: 14/11/2026 tại Phòng họp Nhà máy A. Chủ tọa: Ông Trương Vĩ (张伟 - Giám đốc Nhà máy), Thư ký: Chị Hoa (阮氏花 - Trợ lý Sản xuất), Thành viên: Anh Dũng (陈文勇 - Trưởng xưởng Nhuộm), Chị Lan (黎氏兰 - Trưởng bộ phận QC)."
        );
      }

      if (alsoDownload) {
        saveAs(sample.blob, sample.fileName);
      }
    } catch (err: unknown) {
      setErrorMessage(
        err instanceof Error ? err.message : "Không thể khởi tạo file mẫu .docx."
      );
    }
  };

  // Analyze Audio directly from Browser (100% Client-side)
  const handleAnalyze = async () => {
    setErrorMessage(null);
    setSuccessMessage(null);
    setLastReplaceNotice(null);

    const activeProviderKey = apiKeys[selectedProvider]?.trim();

    if (!activeProviderKey) {
      setErrorMessage(
        `Chưa cấu hình API Key cho ${selectedProvider.toUpperCase()}. Vui lòng bấm nút "Cài đặt API Keys" ở góc phải thanh Header để nhập API Key (lưu tại trình duyệt).`
      );
      setShowKeyModal(true);
      return;
    }

    if (!audioFile) {
      setErrorMessage("Vui lòng kéo thả hoặc chọn file ghi âm cuộc họp ở Vùng 1.");
      return;
    }

    if (!docxFile || !docxBuffer || !docxStructure) {
      setErrorMessage("Vui lòng chọn file mẫu Biên bản Word (.docx) ở Vùng 2.");
      return;
    }

    const activeVariables =
      docxStructure.mode === "template"
        ? docxStructure.variables
        : docxStructure.sections.map((s) => s.id);

    setIsAnalyzing(true);
    setCurrentStage(1);
    setUploadPercent(10);
    setAnalysisStepText(
      `Giai đoạn 1/3: Đang chuẩn bị tải trực tiếp "${audioFile.name}" (${formatFileSize(audioFile.size)}) lên AI...`
    );

    try {
      const responseData = await analyzeAudioClient({
        provider: selectedProvider,
        modelId: selectedModel,
        detailLevel,
        outputLanguage,
        contextNotes,
        rawStructureSummary: docxStructure.rawStructureSummary,
        variables: activeVariables,
        audioFile,
        apiKeys,
        onProgress: (stage, pct, text) => {
          setCurrentStage(stage);
          setUploadPercent(pct);
          setAnalysisStepText(text);
        },
      });

      // Stage 3: Formatting & populating Word structure
      setCurrentStage(3);
      setUploadPercent(100);
      setAnalysisStepText(
        "Giai đoạn 3/3: Đang định dạng cấu trúc bảng biểu & điền dữ liệu vào mẫu Word (.docx)..."
      );

      const returnedSpeakers: SpeakerItem[] = Array.isArray(responseData.speakers)
        ? responseData.speakers.map((s, i) => {
            const lbl = String(s.label || `Người nói ${i + 1}`);
            return {
              id: String(s.id || `speaker_${i + 1}`),
              label: lbl,
              appliedLabel: lbl,
              evidence: String(s.evidence || "Phát biểu trong cuộc họp"),
            };
          })
        : [];

      const returnedAttendees: AttendeeRow[] = Array.isArray(responseData.attendees)
        ? responseData.attendees.map((a, i) => ({
            stt: String(a.stt || i + 1),
            name: String(a.name || ""),
            roleAndDept: String(a.roleAndDept || ""),
            note: String(a.note || ""),
          }))
        : [];

      const returnedActionItems: ActionItemRow[] = Array.isArray(responseData.actionItems)
        ? responseData.actionItems.map((item, i) => ({
            stt: String(item.stt || i + 1),
            department: String(item.department || ""),
            taskContent: String(item.taskContent || ""),
            deadline: String(item.deadline || ""),
            note: String(item.note || ""),
          }))
        : [];

      const returnedFields: Record<string, string> = {};
      for (const v of activeVariables) {
        returnedFields[v] =
          responseData.fields && typeof responseData.fields[v] === "string"
            ? responseData.fields[v]
            : "";
      }

      speakerEditSnapshotRef.current = null;
      setSpeakers(returnedSpeakers);
      setAttendees(returnedAttendees);
      setActionItems(returnedActionItems);
      setFields(returnedFields);
      setHasResult(true);
      setSuccessMessage(
        "Đã hoàn tất phân tích cuộc họp, trích xuất các bảng biểu và tự động xóa bản lưu âm thanh tạm trên đám mây!"
      );

      setTimeout(() => {
        resultsSectionRef.current?.scrollIntoView({ behavior: "smooth", block: "start" });
      }, 150);
    } catch (err: unknown) {
      const msg =
        err instanceof Error ? err.message : "Đã xảy ra lỗi khi phân tích âm thanh.";
      setErrorMessage(msg);
    } finally {
      setIsAnalyzing(false);
      setAnalysisStepText("");
    }
  };

  // Demo Bilingual Factory / Office Result Loader
  const handleLoadSampleResult = () => {
    setErrorMessage(null);
    let currentStruct = docxStructure;
    if (!docxFile || !docxBuffer || !currentStruct) {
      const sample = createCompanyAdaptiveSampleDocx();
      const virtualFile = new File([sample.blob], sample.fileName, {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      });
      currentStruct = analyzeDocxStructure(sample.arrayBuffer);
      setDocxFile(virtualFile);
      setDocxBuffer(sample.arrayBuffer);
      setDocxStructure(currentStruct);
    }

    const demoSpeakers: SpeakerItem[] = [
      {
        id: "speaker_1",
        label: "Ông Trương Vĩ / 张伟",
        appliedLabel: "Ông Trương Vĩ / 张伟",
        evidence:
          "Giám đốc Nhà máy (厂长) — Chủ trì cuộc họp, chỉ đạo tiến độ xuất hàng tháng 11 và tiêu chuẩn kiểm hàng QC",
      },
      {
        id: "speaker_2",
        label: "Chị Nguyễn Thị Hoa / 阮氏花",
        appliedLabel: "Chị Nguyễn Thị Hoa / 阮氏花",
        evidence:
          "Trợ lý Sản xuất (生产助理) — Thư ký cuộc họp, điểm danh các bộ phận và xác nhận thời hạn hoàn thành",
      },
      {
        id: "speaker_3",
        label: "Thành viên 1",
        appliedLabel: "Thành viên 1",
        evidence:
          "Trưởng xưởng Nhuộm (染整车间主管) — Báo cáo công suất 6 máy nhuộm cao áp và đề xuất bảo trì lò hơi số 2",
      },
      {
        id: "speaker_4",
        label: "Chị Lê Thị Lan / 黎氏兰",
        appliedLabel: "Chị Lê Thị Lan / 黎氏兰",
        evidence:
          "Trưởng bộ phận QC (品质部主管) — Báo cáo tỷ lệ đạt chuẩn màu vải Polyester và tiêu chuẩn đóng gói xuất khẩu",
      },
    ];

    const demoAttendees: AttendeeRow[] = [
      {
        stt: "1",
        name: "Ông Trương Vĩ / 张伟",
        roleAndDept: "Giám đốc Nhà máy / 厂长",
        note: "Chủ tọa / 主持人",
      },
      {
        stt: "2",
        name: "Chị Nguyễn Thị Hoa / 阮氏花",
        roleAndDept: "Trợ lý Sản xuất / 生产助理",
        note: "Thư ký / 记录人",
      },
      {
        stt: "3",
        name: "Thành viên 1",
        roleAndDept: "Trưởng xưởng Dệt Nhuộm / 染整车间主管",
        note: "Báo cáo kỹ thuật / 技术汇报",
      },
      {
        stt: "4",
        name: "Chị Lê Thị Lan / 黎氏兰",
        roleAndDept: "Trưởng bộ phận QC / 品质部主管",
        note: "Báo cáo chất lượng / 品质汇报",
      },
      {
        stt: "5",
        name: "Anh Phạm Minh Tuấn / 范明俊",
        roleAndDept: "Trưởng phòng Kế hoạch Đơn hàng / 生产计划部主管",
        note: "Tham dự / 参会",
      },
    ];

    const demoActionItems: ActionItemRow[] = [
      {
        stt: "1",
        department: "Xưởng Dệt Nhuộm (Thành viên 1) / 染整车间",
        taskContent:
          "Hoàn tất bảo trì van áp suất lò hơi số 2 và chạy thử nghiệm 03 mẻ vải mẫu mã PO-2026-89.\n完成2号锅炉压力阀维护，并试运行PO-2026-89批次3缸样布。",
        deadline: "17:00 - 18/11/2026",
        note: "Báo cáo trực tiếp cho Ông Trương Vĩ / 张伟",
      },
      {
        stt: "2",
        department: "Bộ phận QC (Chị Lê Thị Lan / 黎氏兰) / 品质部",
        taskContent:
          "Kiểm tra độ bền màu (Color Fastness) 100% các cuộn vải xuất đi thị trường Nhật Bản.\n对出口日本市场的全部布卷进行100%色牢度检测。",
        deadline: "17:00 - 20/11/2026",
        note: "Phối hợp cùng Thành viên 1 / 与染整部配合",
      },
      {
        stt: "3",
        department: "Bộ phận Kế hoạch & HCNS (Chị Nguyễn Thị Hoa / 阮氏花) / 计划与行政人事部",
        taskContent:
          "Cập nhật lịch tăng ca chuyền hoàn tất và gửi bảng tổng hợp tiến độ hàng ngày trước 16:30.\n更新定型车间加班排程，并于每日16:30前发送进度汇总表。",
        deadline: "Hàng ngày / 每日 16:30",
        note: "Đúng hạn / 按时执行",
      },
    ];

    const bilingualPreset: Record<string, string> = {
      ten_cuoc_hop:
        "Họp Giao ban Tiến độ Sản xuất & Kiểm soát Chất lượng Dệt Nhuộm Tháng 11/2026 / 2026年11月染整生产进度与品质控制例会",
      thoi_gian_dia_diem:
        "08:30 – 10:15 ngày 14/11/2026 tại Phòng họp A1 Khu Nhà máy / 2026年11月14日 08:30–10:15 于厂区A1会议室",
      chu_toa: "Ông Trương Vĩ / 张伟 (Giám đốc Nhà máy / 厂长)",
      thu_ky: "Chị Nguyễn Thị Hoa / 阮氏花 (Trợ lý Sản xuất / 生产助理)",
      thanh_vien_tham_du:
        "- Ông Trương Vĩ / 张伟 (Giám đốc Nhà máy / 厂长)\n- Thành viên 1 (Trưởng xưởng Dệt Nhuộm / 染整车间主管)\n- Chị Lê Thị Lan / 黎氏兰 (Trưởng bộ phận QC / 品质部主管)\n- Chị Nguyễn Thị Hoa / 阮氏花 (Trợ lý Sản xuất / 生产助理)",
      noi_dung_thao_luan:
        "1. Báo cáo sản lượng và tiến độ đơn hàng tháng 11 / 11月份产量与订单进度汇报\n- Thành viên 1 báo cáo tổng sản lượng vải nhuộm hoàn tất trong 2 tuần đầu tháng 11 đạt 420.000 mét (đạt 94% kế hoạch đề ra).\n  Thành viên 1报告11月前两周染整成品布总产量达420,000米（完成计划的94%）。\n- Hiện tại dây chuyền nhuộm số 2 cần tạm dừng 4 tiếng vào chiều Thứ Bảy để cân chỉnh cảm biến nhiệt độ lò hơi.\n  目前2号染整线需于周六下午停机4小时，以校准锅炉温度传感器。\n\n2. Tình hình kiểm soát chất lượng (QC/QA) / 品质控制情况 (QC/QA)\n- Chị Lê Thị Lan / 黎氏兰 báo cáo tỷ lệ hàng loại A đạt 98.7%, tuy nhiên cần lưu ý kiểm soát độ lệch màu (缸差) giữa các mẻ nhuộm của mã hàng Polyester đen đậm.\n  Chị Lê Thị Lan / 黎氏兰报告A级品率达98.7%，但需注意控制特黑涤纶品种各染缸之间的色差（缸差）。",
      y_kien_bo_phan:
        "1. Ý kiến Xưởng Dệt Nhuộm / 染整车间意见\n- Thành viên 1 đề xuất bộ phận Kho vận chuẩn bị sẵn hóa chất trợ nhuộm và thuốc nhuộm phân tán trước 24 giờ cho đơn hàng gấp tuần tới.\n  Thành viên 1建议仓储部提前24小时备齐下周加急订单所需的染化料助剂及分散染料。\n\n2. Ý kiến Bộ phận QC & Kế hoạch / 品质部与计划部意见\n- Chị Lê Thị Lan / 黎氏兰 và Chị Nguyễn Thị Hoa / 阮氏花 thống nhất tăng cường 02 nhân sự kiểm vải đầu cây ngay tại khu vực ra vải máy căng kim (定型机).\n  Chị Lê Thị Lan / 黎氏兰与Chị Nguyễn Thị Hoa / 阮氏花一致同意在定型机出布区增派2名匹头验布员。",
      ket_luan_chi_dao:
        "1. Quyết định của Chủ tọa / 主持人结论与指示\n- Ông Trương Vĩ / 张伟 yêu cầu Thành viên 1 hoàn tất bảo trì thiết bị đúng tiến độ, tuyệt đối không để ảnh hưởng đến lịch xuất cont ngày 22/11/2026.\n  Ông Trương Vĩ / 张伟要求Thành viên 1按期完成设备维护，绝不能影响2026年11月22日的装柜出货计划。\n- Giao Chị Lê Thị Lan / 黎氏兰 giám sát chặt chẽ tiêu chuẩn độ bền màu và gửi báo cáo nghiệm thu cho Chị Nguyễn Thị Hoa / 阮氏花 tổng hợp.\n  交由Chị Lê Thị Lan / 黎氏兰严格把控色牢度标准，并将验收报告发送给Chị Nguyễn Thị Hoa / 阮氏花汇总。",
      ket_luan_va_phan_cong:
        "1. Quyết định của Chủ tọa / 主持人结论与指示\n- Ông Trương Vĩ / 张伟 yêu cầu Thành viên 1 hoàn tất bảo trì thiết bị trước ngày 18/11/2026.\n  Ông Trương Vĩ / 张伟要求Thành viên 1于2026年11月18日前完成设备维护。\n- Giao Chị Lê Thị Lan / 黎氏兰 kiểm tra 100% độ bền màu trước khi đóng gói.\n  交由Chị Lê Thị Lan / 黎氏兰在包装前进行100%色牢度检测。",
    };

    const activeVars =
      currentStruct.mode === "template"
        ? currentStruct.variables
        : currentStruct.sections.map((s) => s.id);

    const populatedFields: Record<string, string> = {};
    for (const v of activeVars) {
      populatedFields[v] =
        bilingualPreset[v] ||
        `1. Nội dung mục ${v} / ${v}内容\n- Ông Trương Vĩ / 张伟 thống nhất phương án triển khai cùng Thành viên 1.\n  Ông Trương Vĩ / 张伟与Thành viên 1一致同意实施方案。`;
    }

    speakerEditSnapshotRef.current = null;
    setSpeakers(demoSpeakers);
    setAttendees(demoAttendees);
    setActionItems(demoActionItems);
    setFields(populatedFields);
    setHasResult(true);
    setSuccessMessage(
      "Đã nạp dữ liệu Biên bản Song ngữ Việt - Trung mẫu! Bạn có thể thử sửa 'Thành viên 1' thành 'Anh Trần Văn Dũng / 陈文勇' để thấy cả bảng Thành phần tham dự, Nội dung và Bảng Công việc tự động cập nhật đồng loạt."
    );

    setTimeout(() => {
      resultsSectionRef.current?.scrollIntoView({ behavior: "smooth", block: "start" });
    }, 150);
  };

  // Count total occurrences of a speaker label across fields + attendees table + action items table
  const countOccurrencesAll = useCallback(
    (labelToFind: string): number => {
      const trimmed = labelToFind.trim();
      if (!trimmed) return 0;
      let count = 0;

      const countInStr = (str: string) => {
        if (!str) return;
        let pos = 0;
        while ((pos = str.indexOf(trimmed, pos)) !== -1) {
          count++;
          pos += trimmed.length;
        }
      };

      Object.values(fields).forEach(countInStr);
      attendees.forEach((a) => {
        countInStr(a.name);
        countInStr(a.roleAndDept);
        countInStr(a.note);
      });
      actionItems.forEach((item) => {
        countInStr(item.department);
        countInStr(item.taskContent);
        countInStr(item.note);
      });

      return count;
    },
    [fields, attendees, actionItems]
  );

  // Speaker Focus Snapshot
  const handleSpeakerFocus = (speaker: SpeakerItem) => {
    speakerEditSnapshotRef.current = {
      speakerId: speaker.id,
      sourceLabel: speaker.appliedLabel,
      baseFields: { ...fields },
      baseAttendees: attendees.map((a) => ({ ...a })),
      baseActionItems: actionItems.map((i) => ({ ...i })),
    };
  };

  // Speaker Name Batch Replace across Fields + Attendees Table + Action Items Table
  const handleSpeakerNameChange = (speakerId: string, newLabel: string) => {
    const targetSpeaker = speakers.find((s) => s.id === speakerId);
    if (!targetSpeaker) return;

    if (
      !speakerEditSnapshotRef.current ||
      speakerEditSnapshotRef.current.speakerId !== speakerId
    ) {
      speakerEditSnapshotRef.current = {
        speakerId,
        sourceLabel: targetSpeaker.appliedLabel,
        baseFields: { ...fields },
        baseAttendees: attendees.map((a) => ({ ...a })),
        baseActionItems: actionItems.map((i) => ({ ...i })),
      };
    }

    const { sourceLabel, baseFields, baseAttendees, baseActionItems } =
      speakerEditSnapshotRef.current;
    const trimmedNew = newLabel.trim();
    const trimmedSource = sourceLabel.trim();

    if (!trimmedNew || !trimmedSource) {
      setSpeakers((prev) =>
        prev.map((s) => (s.id === speakerId ? { ...s, label: newLabel } : s))
      );
      return;
    }

    let replacedCount = 0;
    const replaceStr = (str: string): string => {
      if (!str || !str.includes(trimmedSource)) return str;
      const parts = str.split(trimmedSource);
      replacedCount += parts.length - 1;
      return parts.join(newLabel);
    };

    const updatedFields: Record<string, string> = {};
    for (const [k, v] of Object.entries(baseFields)) {
      updatedFields[k] = replaceStr(v);
    }

    const updatedAttendees = baseAttendees.map((a) => ({
      ...a,
      name: replaceStr(a.name),
      roleAndDept: replaceStr(a.roleAndDept),
      note: replaceStr(a.note),
    }));

    const updatedActionItems = baseActionItems.map((item) => ({
      ...item,
      department: replaceStr(item.department),
      taskContent: replaceStr(item.taskContent),
      note: replaceStr(item.note),
    }));

    setFields(updatedFields);
    setAttendees(updatedAttendees);
    setActionItems(updatedActionItems);
    setSpeakers((prev) =>
      prev.map((s) =>
        s.id === speakerId
          ? { ...s, label: newLabel, appliedLabel: newLabel }
          : s
      )
    );

    if (replacedCount > 0 && trimmedNew !== trimmedSource) {
      setLastReplaceNotice(
        `Đã thay thế tự động ${replacedCount} vị trí từ "${trimmedSource}" → "${newLabel}" trên toàn bộ biên bản & bảng biểu.`
      );
    }
  };

  const handleSpeakerBlur = (speakerId: string) => {
    setSpeakers((prev) =>
      prev.map((s) => {
        if (s.id !== speakerId) return s;
        const finalLabel = s.label.trim() ? s.label : s.appliedLabel;
        return { ...s, label: finalLabel, appliedLabel: finalLabel };
      })
    );
    speakerEditSnapshotRef.current = null;
  };

  const handleFieldChange = (varName: string, newValue: string) => {
    speakerEditSnapshotRef.current = null;
    setFields((prev) => ({ ...prev, [varName]: newValue }));
  };

  // Export & Download Completed .docx
  const handleDownloadDocx = () => {
    setErrorMessage(null);
    if (!docxBuffer || !docxFile || !docxStructure) {
      setErrorMessage("Không tìm thấy dữ liệu file mẫu Word (.docx) gốc để xuất file.");
      return;
    }

    try {
      const outputBlob = generateSmartDocx(
        docxBuffer,
        docxStructure,
        fields,
        attendees,
        actionItems
      );
      const baseName = docxFile.name.replace(/\.docx$/i, "");
      const langSuffix =
        outputLanguage === "vi-zh"
          ? "Song_Ngu_Viet_Trung"
          : outputLanguage === "zh"
          ? "ZH"
          : "VI";
      const dateStr = new Date().toISOString().slice(0, 10);
      const downloadName = `${baseName}_${langSuffix}_${dateStr}.docx`;

      saveAs(outputBlob, downloadName);
    } catch (err: unknown) {
      const msg =
        err instanceof Error ? err.message : "Lỗi khi xuất file Word (.docx).";
      setErrorMessage(`Không thể xuất file Word: ${msg}`);
    }
  };

  const currentProviderModels =
    providerModels[selectedProvider] || DEFAULT_PROVIDER_MODELS[selectedProvider] || [];

  const isCurrentProviderReady =
    Boolean(apiKeys[selectedProvider]?.trim()) || serverConfigured[selectedProvider];

  const editableSections =
    docxStructure?.mode === "template"
      ? docxStructure.variables.map((v) => ({
          id: v,
          label: `Trường biến {{${v}}}`,
          placeholder: `Nhập nội dung cho {{${v}}}...`,
        }))
      : docxStructure?.sections || ADAPTIVE_DEFAULT_SECTIONS;

  return (
    <div className="min-h-screen flex flex-col bg-slate-50 text-slate-800">
      {/* 1. TOP HEADER BAR: 2-Level Model Selector + API Keys Settings Modal Button */}
      <header className="sticky top-0 z-30 border-b border-slate-200/90 bg-white/95 backdrop-blur-md shadow-sm">
        <div className="mx-auto max-w-7xl px-4 py-3 sm:px-6 lg:px-8">
          <div className="flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
            {/* Brand Identity */}
            <div className="flex items-center gap-3">
              <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-blue-600 text-white shadow-sm shadow-blue-600/25">
                <FileCheck2 className="h-5 w-5" />
              </div>
              <div>
                <div className="flex flex-wrap items-center gap-2">
                  <h1 className="text-base font-bold tracking-tight text-slate-900 sm:text-lg">
                    SmartMinutes AI
                  </h1>
                  <span className="inline-flex items-center rounded-full bg-blue-50 px-2 py-0.5 text-[11px] font-semibold text-blue-700 ring-1 ring-inset ring-blue-600/20">
                    Việt - Trung Enterprise
                  </span>
                  <span className="inline-flex items-center rounded-full bg-emerald-50 px-2 py-0.5 text-[11px] font-medium text-emerald-700 ring-1 ring-inset ring-emerald-600/20">
                    Audio 8–9h (2GB)
                  </span>
                </div>
                <p className="text-xs text-slate-500">
                  Tự động nghe ghi âm cuộc họp, dịch song ngữ Việt - Trung &amp; thích ứng mọi mẫu Word (.docx)
                </p>
              </div>
            </div>

            {/* 2-Level Provider/Model Selector + API Keys Settings Button */}
            <div className="flex flex-wrap items-center gap-2">
              {/* Level 1: Provider Dropdown */}
              <div className="flex items-center gap-1.5">
                <Cpu className="hidden sm:block h-4 w-4 text-slate-400" />
                <select
                  value={selectedProvider}
                  onChange={(e) => handleProviderChange(e.target.value as ProviderId)}
                  aria-label="Chọn Nhà cung cấp AI"
                  className="rounded-lg border border-slate-200 bg-slate-50/80 px-2.5 py-2 text-xs font-semibold text-slate-800 transition focus:border-blue-600 focus:bg-white focus:outline-none focus:ring-2 focus:ring-blue-500/20"
                >
                  {PROVIDERS.map((p) => (
                    <option key={p.id} value={p.id}>
                      {p.label}
                    </option>
                  ))}
                </select>
              </div>

              {/* Level 2: Specific Model Dropdown */}
              <select
                value={selectedModel}
                onChange={(e) => setSelectedModel(e.target.value)}
                aria-label="Chọn Model cụ thể"
                className="w-52 sm:w-60 rounded-lg border border-slate-200 bg-slate-50/80 px-2.5 py-2 text-xs font-medium text-slate-800 transition focus:border-blue-600 focus:bg-white focus:outline-none focus:ring-2 focus:ring-blue-500/20"
              >
                {currentProviderModels.map((m) => (
                  <option key={m.id} value={m.id}>
                    {m.name}
                  </option>
                ))}
              </select>

              {/* Refresh Models Button */}
              <button
                type="button"
                onClick={handleRefreshModels}
                disabled={isRefreshingModels}
                title="Tải danh sách các phiên bản Model mới nhất của nhà cung cấp đang chọn"
                className="inline-flex shrink-0 items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs font-medium text-slate-700 shadow-sm transition hover:border-blue-300 hover:bg-blue-50/50 hover:text-blue-700 disabled:opacity-50"
              >
                <RefreshCw
                  className={`h-3.5 w-3.5 ${
                    isRefreshingModels ? "animate-spin text-blue-600" : ""
                  }`}
                />
                <span className="hidden xl:inline">Làm mới Model</span>
              </button>

              {/* API Keys Settings Modal Trigger Button */}
              <button
                type="button"
                onClick={() => setShowKeyModal(true)}
                className={`inline-flex shrink-0 items-center gap-1.5 rounded-lg border px-3 py-2 text-xs font-semibold shadow-sm transition ${
                  isCurrentProviderReady
                    ? "border-emerald-200 bg-emerald-50/70 text-emerald-800 hover:bg-emerald-100"
                    : "border-amber-300 bg-amber-50 text-amber-900 hover:bg-amber-100"
                }`}
              >
                <Settings className="h-3.5 w-3.5" />
                <span>Cài đặt API Keys</span>
                <span
                  className={`h-2 w-2 rounded-full ${
                    isCurrentProviderReady ? "bg-emerald-500" : "bg-amber-500 animate-pulse"
                  }`}
                />
              </button>
            </div>
          </div>

          {modelStatusMsg && (
            <div
              className={`mt-2 flex items-center justify-between rounded-lg px-3 py-1.5 text-xs ${
                modelStatusMsg.type === "success"
                  ? "bg-emerald-50 text-emerald-800 border border-emerald-200"
                  : "bg-rose-50 text-rose-700 border border-rose-200"
              }`}
            >
              <div className="flex items-center gap-1.5">
                {modelStatusMsg.type === "success" ? (
                  <CheckCircle2 className="h-3.5 w-3.5 shrink-0 text-emerald-600" />
                ) : (
                  <AlertCircle className="h-3.5 w-3.5 shrink-0 text-rose-600" />
                )}
                <span>{modelStatusMsg.text}</span>
              </div>
              <button
                type="button"
                onClick={() => setModelStatusMsg(null)}
                className="ml-2 text-xs font-medium underline opacity-75 hover:opacity-100"
              >
                Đóng
              </button>
            </div>
          )}
        </div>
      </header>

      {/* MODAL: CÀI ĐẶT API KEYS ĐA MÔ HÌNH (.env.local + localStorage) */}
      {showKeyModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4 backdrop-blur-xs">
          <div className="w-full max-w-lg rounded-2xl border border-slate-200 bg-white p-6 shadow-xl">
            <div className="flex items-start justify-between gap-3 border-b border-slate-100 pb-4">
              <div className="flex items-center gap-2.5">
                <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-blue-50 text-blue-600">
                  <KeyRound className="h-5 w-5" />
                </div>
                <div>
                  <h3 className="text-base font-bold text-slate-900">
                    Cài đặt API Keys (Lưu an toàn trên Trình duyệt)
                  </h3>
                  <p className="text-xs text-slate-500">
                    API Key được lưu trực tiếp trong <code className="font-mono text-blue-700">localStorage</code> trên trình duyệt của bạn, gọi thẳng tới Google/OpenAI/Claude mà không qua máy chủ trung gian.
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setShowKeyModal(false)}
                className="rounded-lg p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-600"
              >
                <X className="h-5 w-5" />
              </button>
            </div>

            <div className="mt-4 space-y-3.5">
              {(
                [
                  {
                    id: "gemini",
                    envName: "GEMINI_API_KEY",
                    label: "Google Gemini API Key (Khuyên dùng - Nghe trực tiếp audio 2GB)",
                    placeholder: "AIzaSy...",
                  },
                  {
                    id: "openai",
                    envName: "OPENAI_API_KEY",
                    label: "OpenAI API Key (GPT-4o / o3 / Whisper)",
                    placeholder: "sk-proj-...",
                  },
                  {
                    id: "anthropic",
                    envName: "ANTHROPIC_API_KEY",
                    label: "Anthropic API Key (Claude 3.7 / Claude 4)",
                    placeholder: "sk-ant-...",
                  },
                  {
                    id: "openrouter",
                    envName: "OPENROUTER_API_KEY",
                    label: "OpenRouter API Key",
                    placeholder: "sk-or-v1-...",
                  },
                ] as const
              ).map((item) => {
                const isVisible = visibleKeyFields[item.id];
                const hasKey =
                  Boolean(apiKeys[item.id]?.trim()) || serverConfigured[item.id];
                return (
                  <div key={item.id} className="space-y-1">
                    <div className="flex items-center justify-between text-xs">
                      <label className="font-semibold text-slate-700">
                        {item.label}
                      </label>
                      <span
                        className={`inline-flex items-center gap-1 rounded px-1.5 py-0.5 text-[10px] font-medium ${
                          hasKey
                            ? "bg-emerald-50 text-emerald-700"
                            : "bg-slate-100 text-slate-500"
                        }`}
                      >
                        {hasKey ? "Đã có Key" : "Chưa cấu hình"}
                      </span>
                    </div>
                    <div className="relative">
                      <input
                        type={isVisible ? "text" : "password"}
                        value={apiKeys[item.id]}
                        onChange={(e) =>
                          setApiKeys((prev) => ({
                            ...prev,
                            [item.id]: e.target.value,
                          }))
                        }
                        placeholder={`${item.placeholder} (${item.envName})`}
                        className="w-full rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 pr-9 font-mono text-xs text-slate-800 focus:border-blue-600 focus:bg-white focus:outline-none focus:ring-2 focus:ring-blue-500/20"
                      />
                      <button
                        type="button"
                        onClick={() =>
                          setVisibleKeyFields((prev) => ({
                            ...prev,
                            [item.id]: !prev[item.id],
                          }))
                        }
                        className="absolute inset-y-0 right-0 flex items-center pr-2.5 text-slate-400 hover:text-slate-600"
                      >
                        {isVisible ? (
                          <EyeOff className="h-4 w-4" />
                        ) : (
                          <Eye className="h-4 w-4" />
                        )}
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>

            <div className="mt-6 flex items-center justify-end gap-2.5 border-t border-slate-100 pt-4">
              <button
                type="button"
                onClick={() => setShowKeyModal(false)}
                className="rounded-lg border border-slate-200 px-4 py-2 text-xs font-medium text-slate-600 hover:bg-slate-50"
              >
                Đóng
              </button>
              <button
                type="button"
                onClick={handleSaveApiKeysModal}
                disabled={isSavingKeys}
                className="inline-flex items-center gap-1.5 rounded-lg bg-blue-600 px-4 py-2 text-xs font-semibold text-white shadow-sm hover:bg-blue-700 disabled:opacity-50"
              >
                {isSavingKeys ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                ) : (
                  <Check className="h-3.5 w-3.5" />
                )}
                <span>Lưu vào Trình duyệt (localStorage)</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MAIN WORKSPACE CONTENT */}
      <main className="mx-auto w-full max-w-7xl flex-1 px-4 py-6 sm:px-6 lg:px-8 space-y-8">
        {errorMessage && (
          <div className="flex items-start gap-3 rounded-xl border border-rose-200 bg-rose-50/90 p-4 text-sm text-rose-800 shadow-sm">
            <AlertCircle className="mt-0.5 h-5 w-5 shrink-0 text-rose-600" />
            <div className="flex-1">
              <p className="font-semibold text-rose-900">Thông báo lỗi</p>
              <p className="mt-0.5 text-rose-700">{errorMessage}</p>
            </div>
            <button
              type="button"
              onClick={() => setErrorMessage(null)}
              className="rounded-lg px-2 py-1 text-xs font-medium text-rose-700 hover:bg-rose-100"
            >
              Đóng
            </button>
          </div>
        )}

        {successMessage && (
          <div className="flex items-start gap-3 rounded-xl border border-emerald-200 bg-emerald-50/90 p-4 text-sm text-emerald-900 shadow-sm">
            <CheckCircle2 className="mt-0.5 h-5 w-5 shrink-0 text-emerald-600" />
            <div className="flex-1">
              <p className="font-semibold text-emerald-900">Hoàn tất xử lý</p>
              <p className="mt-0.5 text-emerald-700">{successMessage}</p>
            </div>
            <button
              type="button"
              onClick={() => setSuccessMessage(null)}
              className="rounded-lg px-2 py-1 text-xs font-medium text-emerald-700 hover:bg-emerald-100"
            >
              Đóng
            </button>
          </div>
        )}

        {/* SECTION 1: 4 MAIN INPUT ZONES */}
        <section className="space-y-6">
          <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
            <div>
              <h2 className="text-lg font-bold text-slate-900 flex items-center gap-2">
                <span className="flex h-6 w-6 items-center justify-center rounded-full bg-blue-600 text-xs font-bold text-white">
                  1
                </span>
                Thiết lập Dữ liệu Đầu vào Cuộc họp
              </h2>
              <p className="mt-0.5 text-xs text-slate-500">
                Hỗ trợ mọi file mẫu Word (.docx) thực tế của công ty/nhà máy (không bắt buộc thẻ {"{{...}}"}) và file ghi âm dài tới 8–9 tiếng (2GB).
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => handleUseBuiltInDocx("company-adaptive", false)}
                className="inline-flex items-center gap-1.5 rounded-lg border border-blue-200 bg-blue-50/80 px-3 py-1.5 text-xs font-medium text-blue-700 transition hover:bg-blue-100"
              >
                <FileText className="h-3.5 w-3.5" />
                Mẫu Biên bản Công ty Song ngữ (Không cần {"{{...}}"})
              </button>
              <button
                type="button"
                onClick={handleLoadSampleResult}
                className="inline-flex items-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50/80 px-3 py-1.5 text-xs font-semibold text-indigo-700 shadow-sm transition hover:bg-indigo-100"
              >
                <Wand2 className="h-3.5 w-3.5 text-indigo-600" />
                Nạp Kết quả Song ngữ Việt - Trung Mẫu (Demo)
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 gap-6 lg:grid-cols-2">
            {/* VÙNG 1: File ghi âm cuộc họp (Lên tới 8-9 tiếng / 2GB) */}
            <div className="flex flex-col rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
              <div className="mb-3 flex items-center justify-between">
                <div className="flex items-center gap-2">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-blue-50 text-blue-600">
                    <FileAudio className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-slate-900">
                      Vùng 1: File ghi âm cuộc họp (Tối đa 8–9 tiếng / 2GB)
                    </h3>
                    <p className="text-xs text-slate-500">
                      Hỗ trợ .mp3, .m4a, .wav, .ogg, .mp4 — Truyền tải qua Stream Upload không tràn RAM
                    </p>
                  </div>
                </div>
                <span className="rounded-md bg-blue-50 px-2 py-0.5 text-[11px] font-semibold text-blue-700">
                  Max 2GB
                </span>
              </div>

              <input
                ref={audioInputRef}
                type="file"
                accept=".mp3,.m4a,.wav,.ogg,.mp4,audio/*,video/mp4"
                onChange={(e) => handleAudioSelect(e.target.files?.[0] || null)}
                className="hidden"
              />

              {!audioFile ? (
                <div
                  onDragOver={(e) => {
                    e.preventDefault();
                    setIsDraggingAudio(true);
                  }}
                  onDragLeave={() => setIsDraggingAudio(false)}
                  onDrop={(e) => {
                    e.preventDefault();
                    setIsDraggingAudio(false);
                    handleAudioSelect(e.dataTransfer.files?.[0] || null);
                  }}
                  onClick={() => audioInputRef.current?.click()}
                  className={`flex flex-1 cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed p-6 text-center transition ${
                    isDraggingAudio
                      ? "border-blue-500 bg-blue-50/70"
                      : "border-slate-200 bg-slate-50/60 hover:border-blue-400 hover:bg-blue-50/30"
                  }`}
                >
                  <div className="mb-2.5 flex h-11 w-11 items-center justify-center rounded-full bg-white text-blue-600 shadow-sm ring-1 ring-slate-200">
                    <UploadCloud className="h-5 w-5" />
                  </div>
                  <p className="text-sm font-medium text-slate-700">
                    Kéo thả file ghi âm vào đây hoặc{" "}
                    <span className="text-blue-600 underline">chọn từ máy tính</span>
                  </p>
                  <p className="mt-1 text-xs text-slate-400">
                    Hỗ trợ cuộc họp dài 4–9 tiếng (.mp3, .m4a, .wav, .ogg, .mp4 — Tối đa 2GB)
                  </p>
                </div>
              ) : (
                <div className="flex flex-1 flex-col justify-between rounded-xl border border-blue-200 bg-blue-50/40 p-4">
                  <div className="flex items-start justify-between gap-3">
                    <div className="flex items-start gap-3 min-w-0">
                      <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-blue-600 text-white shadow-sm">
                        <FileAudio className="h-5 w-5" />
                      </div>
                      <div className="min-w-0">
                        <p className="truncate text-sm font-semibold text-slate-900">
                          {audioFile.name}
                        </p>
                        <div className="mt-1 flex flex-wrap items-center gap-2 text-xs text-slate-600">
                          <span className="inline-flex items-center rounded-md bg-white px-2 py-0.5 font-medium text-blue-700 ring-1 ring-inset ring-blue-200">
                            Dung lượng: {formatFileSize(audioFile.size)}
                          </span>
                          <span className="inline-flex items-center gap-1 text-emerald-700">
                            <CheckCircle2 className="h-3.5 w-3.5" />
                            Stream Upload sẵn sàng
                          </span>
                        </div>
                      </div>
                    </div>

                    <button
                      type="button"
                      onClick={() => {
                        setAudioFile(null);
                        if (audioPreviewUrl) URL.revokeObjectURL(audioPreviewUrl);
                        setAudioPreviewUrl(null);
                        if (audioInputRef.current) audioInputRef.current.value = "";
                      }}
                      title="Xóa file ghi âm"
                      className="rounded-lg p-1.5 text-slate-400 transition hover:bg-rose-50 hover:text-rose-600"
                    >
                      <Trash2 className="h-4 w-4" />
                    </button>
                  </div>

                  {audioPreviewUrl && (
                    <div className="mt-3 pt-3 border-t border-blue-100">
                      <audio controls src={audioPreviewUrl} className="h-9 w-full" />
                    </div>
                  )}
                </div>
              )}
            </div>

            {/* VÙNG 2: File mẫu Biên bản Word (.docx) - Tự động thích ứng mọi mẫu công ty */}
            <div className="flex flex-col rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
              <div className="mb-3 flex items-center justify-between">
                <div className="flex items-center gap-2">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-indigo-50 text-indigo-600">
                    <FileText className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-slate-900">
                      Vùng 2: File mẫu Biên bản Word (.docx) của Công ty
                    </h3>
                    <p className="text-xs text-slate-500">
                      Nhận <strong>mọi file .docx thực tế</strong> (biên bản họp cũ hoặc biểu mẫu có/không có thẻ {"{{...}}"})
                    </p>
                  </div>
                </div>
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => handleUseBuiltInDocx("company-adaptive", true)}
                    className="inline-flex items-center gap-1 text-xs font-medium text-indigo-600 hover:text-indigo-800 hover:underline"
                  >
                    <FileDown className="h-3.5 w-3.5" />
                    Tải file .docx mẫu
                  </button>
                </div>
              </div>

              <input
                ref={docxInputRef}
                type="file"
                accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                onChange={(e) => handleDocxSelect(e.target.files?.[0] || null)}
                className="hidden"
              />

              {!docxFile || !docxStructure ? (
                <div
                  onDragOver={(e) => {
                    e.preventDefault();
                    setIsDraggingDocx(true);
                  }}
                  onDragLeave={() => setIsDraggingDocx(false)}
                  onDrop={(e) => {
                    e.preventDefault();
                    setIsDraggingDocx(false);
                    handleDocxSelect(e.dataTransfer.files?.[0] || null);
                  }}
                  onClick={() => docxInputRef.current?.click()}
                  className={`flex flex-1 cursor-pointer flex-col items-center justify-center rounded-xl border-2 border-dashed p-6 text-center transition ${
                    isDraggingDocx
                      ? "border-indigo-500 bg-indigo-50/70"
                      : "border-slate-200 bg-slate-50/60 hover:border-indigo-400 hover:bg-indigo-50/30"
                  }`}
                >
                  <div className="mb-2.5 flex h-11 w-11 items-center justify-center rounded-full bg-white text-indigo-600 shadow-sm ring-1 ring-slate-200">
                    <FileText className="h-5 w-5" />
                  </div>
                  <p className="text-sm font-medium text-slate-700">
                    Kéo thả bất kỳ file <span className="font-semibold">.docx</span> nào của công ty vào đây hoặc{" "}
                    <span className="text-indigo-600 underline">chọn file</span>
                  </p>
                  <p className="mt-1 text-xs text-slate-400">
                    Tự động nhận diện bảng Thành phần tham dự, các mục nội dung &amp; bảng Công việc cần làm
                  </p>
                </div>
              ) : (
                <div className="flex flex-1 flex-col justify-between rounded-xl border border-indigo-200 bg-indigo-50/30 p-4">
                  <div className="flex items-start justify-between gap-3">
                    <div className="flex items-start gap-3 min-w-0">
                      <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl bg-indigo-600 text-white shadow-sm">
                        <FileText className="h-5 w-5" />
                      </div>
                      <div className="min-w-0">
                        <p className="truncate text-sm font-semibold text-slate-900">
                          {docxFile.name}
                        </p>
                        <div className="mt-1 flex flex-wrap items-center gap-1.5 text-xs">
                          <span className="inline-flex items-center rounded-md bg-white px-2 py-0.5 font-medium text-indigo-700 ring-1 ring-inset ring-indigo-200">
                            {formatFileSize(docxFile.size)}
                          </span>
                          {docxStructure.mode === "adaptive" ? (
                            <span className="inline-flex items-center gap-1 rounded-md bg-emerald-50 px-2 py-0.5 font-medium text-emerald-700 ring-1 ring-inset ring-emerald-200">
                              <CheckCircle2 className="h-3.5 w-3.5" />
                              Tự động thích ứng cấu trúc Công ty
                            </span>
                          ) : (
                            <span className="inline-flex items-center gap-1 rounded-md bg-blue-50 px-2 py-0.5 font-medium text-blue-700 ring-1 ring-inset ring-blue-200">
                              <CheckCircle2 className="h-3.5 w-3.5" />
                              Chế độ Thẻ biến ({docxStructure.variables.length} thẻ)
                            </span>
                          )}
                        </div>
                      </div>
                    </div>

                    <div className="flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => docxInputRef.current?.click()}
                        className="rounded-lg px-2 py-1 text-xs font-medium text-indigo-700 hover:bg-indigo-100"
                      >
                        Đổi file
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setDocxFile(null);
                          setDocxBuffer(null);
                          setDocxStructure(null);
                          if (docxInputRef.current) docxInputRef.current.value = "";
                        }}
                        title="Xóa file mẫu"
                        className="rounded-lg p-1.5 text-slate-400 transition hover:bg-rose-50 hover:text-rose-600"
                      >
                        <Trash2 className="h-4 w-4" />
                      </button>
                    </div>
                  </div>

                  {/* Detected Structure Summary Badges */}
                  <div className="mt-3 pt-3 border-t border-indigo-100 space-y-2">
                    <div className="flex flex-wrap gap-1.5">
                      {docxStructure.hasAttendeesTable && (
                        <span className="inline-flex items-center gap-1 rounded-md bg-white px-2 py-0.5 text-[11px] font-medium text-emerald-700 ring-1 ring-inset ring-emerald-200">
                          <Table2 className="h-3 w-3" />
                          Bảng Thành phần tham dự ({docxStructure.attendeesColumns.length} cột)
                        </span>
                      )}
                      {docxStructure.hasActionItemsTable && (
                        <span className="inline-flex items-center gap-1 rounded-md bg-white px-2 py-0.5 text-[11px] font-medium text-blue-700 ring-1 ring-inset ring-blue-200">
                          <ListChecks className="h-3 w-3" />
                          Bảng Công việc cần làm ({docxStructure.actionItemsColumns.length} cột)
                        </span>
                      )}
                      {docxStructure.mode === "template" ? (
                        docxStructure.variables.map((v) => (
                          <span
                            key={v}
                            className="inline-flex items-center rounded-md bg-white px-2 py-0.5 font-mono text-[11px] font-medium text-indigo-700 ring-1 ring-inset ring-indigo-200"
                          >
                            {`{{${v}}}`}
                          </span>
                        ))
                      ) : (
                        <span className="inline-flex items-center rounded-md bg-white px-2 py-0.5 text-[11px] font-medium text-slate-600 ring-1 ring-inset ring-slate-200">
                          7 mục Nội dung &amp; Kết luận tự động điền
                        </span>
                      )}
                    </div>
                  </div>
                </div>
              )}
            </div>

            {/* VÙNG 3: Ngữ cảnh nhân sự & Ghi chú bổ sung */}
            <div className="flex flex-col rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
              <div className="mb-3 flex items-center justify-between">
                <div className="flex items-center gap-2">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-emerald-50 text-emerald-600">
                    <Users className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-slate-900">
                      Vùng 3: Ngữ cảnh nhân sự, Thuật ngữ &amp; Ghi chú bổ sung
                    </h3>
                    <p className="text-xs text-slate-500">
                      Nhập danh sách thành viên, chức vụ Việt/Trung, tên xưởng/mã đơn hàng để AI nhận diện chính xác
                    </p>
                  </div>
                </div>
                <span className="rounded-md bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-500">
                  Tùy chọn
                </span>
              </div>

              <textarea
                rows={4}
                value={contextNotes}
                onChange={(e) => setContextNotes(e.target.value)}
                placeholder="Ví dụ: Ngày họp: 14/11/2026 tại Phòng họp Nhà máy A. Chủ tọa: Ông Trương Vĩ (张伟 - Giám đốc Nhà máy), Thư ký: Chị Hoa (Trợ lý SX), Thành viên: Anh Dũng (Xưởng Nhuộm), Chị Lan (QC)..."
                className="w-full flex-1 resize-none rounded-xl border border-slate-200 bg-slate-50/50 p-3.5 text-sm text-slate-800 placeholder:text-slate-400 transition focus:border-blue-600 focus:bg-white focus:outline-none focus:ring-2 focus:ring-blue-500/20"
              />
            </div>

            {/* VÙNG 4: Ngôn ngữ xuất biên bản (Song ngữ Việt - Trung) & Mức độ chi tiết */}
            <div className="flex flex-col justify-between rounded-2xl border border-slate-200 bg-white p-5 shadow-sm space-y-4">
              {/* Sub-zone 4A: Output Language Selector */}
              <div>
                <div className="mb-2.5 flex items-center gap-2">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-indigo-50 text-indigo-600">
                    <Languages className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-slate-900">
                      Ngôn ngữ xuất biên bản (Chuẩn Văn phòng / Nhà máy)
                    </h3>
                    <p className="text-xs text-slate-500">
                      Tự động dịch thuật ngữ sản xuất, dệt nhuộm, QC, HCNS &amp; trình bày song ngữ đồng bộ
                    </p>
                  </div>
                </div>

                <div
                  role="radiogroup"
                  aria-label="Ngôn ngữ xuất biên bản"
                  className="grid grid-cols-3 gap-1.5 rounded-xl bg-slate-100 p-1"
                >
                  {(
                    [
                      { id: "vi", label: "Tiếng Việt" },
                      { id: "vi-zh", label: "Song ngữ Việt - Trung (Mặc định)" },
                      { id: "zh", label: "Tiếng Trung (中文)" },
                    ] as const
                  ).map((lang) => {
                    const active = outputLanguage === lang.id;
                    return (
                      <button
                        key={lang.id}
                        type="button"
                        role="radio"
                        aria-checked={active}
                        onClick={() => setOutputLanguage(lang.id)}
                        className={`rounded-lg px-2.5 py-2 text-xs font-semibold transition ${
                          active
                            ? "bg-indigo-600 text-white shadow-sm"
                            : "text-slate-600 hover:text-slate-900"
                        }`}
                      >
                        {lang.label}
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* Sub-zone 4B: Detail Level Selector */}
              <div className="pt-2 border-t border-slate-100">
                <div className="mb-2.5 flex items-center gap-2">
                  <div className="flex h-7 w-7 items-center justify-center rounded-lg bg-amber-50 text-amber-600">
                    <SlidersHorizontal className="h-3.5 w-3.5" />
                  </div>
                  <h3 className="text-xs font-semibold text-slate-800">
                    Mức độ chi tiết của biên bản:
                  </h3>
                </div>

                <div
                  role="radiogroup"
                  aria-label="Mức độ chi tiết của biên bản"
                  className="grid grid-cols-3 gap-1.5 rounded-xl bg-slate-100 p-1"
                >
                  {(
                    [
                      { id: "concise", label: "Tóm tắt ngắn gọn" },
                      { id: "standard", label: "Tiêu chuẩn (Mặc định)" },
                      { id: "detailed", label: "Chi tiết" },
                    ] as const
                  ).map((item) => {
                    const active = detailLevel === item.id;
                    return (
                      <button
                        key={item.id}
                        type="button"
                        role="radio"
                        aria-checked={active}
                        onClick={() => setDetailLevel(item.id)}
                        className={`rounded-lg px-2.5 py-1.5 text-xs font-semibold transition ${
                          active
                            ? "bg-white text-blue-700 shadow-sm ring-1 ring-slate-200/80"
                            : "text-slate-600 hover:text-slate-900"
                        }`}
                      >
                        {item.label}
                      </button>
                    );
                  })}
                </div>
              </div>
            </div>
          </div>

          {/* Primary Action Bar */}
          <div className="flex flex-col items-center justify-between gap-4 rounded-2xl border border-blue-100 bg-gradient-to-r from-blue-50/80 via-indigo-50/50 to-slate-50 p-5 shadow-sm sm:flex-row">
            <div className="flex items-start gap-3">
              <ShieldCheck className="mt-0.5 h-5 w-5 shrink-0 text-blue-600" />
              <div className="text-xs text-slate-600 space-y-0.5">
                <p className="font-semibold text-slate-800">
                  Stream Upload 2GB &amp; Tự động Bảo mật Dữ liệu Cuộc họp
                </p>
                <p>
                  Đang dùng: <strong className="text-blue-700">{selectedProvider.toUpperCase()} ({selectedModel})</strong> — Ngôn ngữ:{" "}
                  <strong className="text-indigo-700">
                    {outputLanguage === "vi-zh"
                      ? "Song ngữ Việt - Trung (越中双语)"
                      : outputLanguage === "zh"
                      ? "Tiếng Trung (中文)"
                      : "Tiếng Việt"}
                  </strong>
                </p>
              </div>
            </div>

            <button
              type="button"
              onClick={handleAnalyze}
              disabled={isAnalyzing}
              className="inline-flex w-full sm:w-auto shrink-0 items-center justify-center gap-2.5 rounded-xl bg-blue-600 px-6 py-3.5 text-sm font-semibold text-white shadow-md shadow-blue-600/25 transition hover:bg-blue-700 focus:outline-none focus:ring-2 focus:ring-blue-500 focus:ring-offset-2 disabled:cursor-not-allowed disabled:opacity-60"
            >
              {isAnalyzing ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  <span>Đang xử lý...</span>
                </>
              ) : (
                <>
                  <Sparkles className="h-4 w-4" />
                  <span>Phân tích &amp; Tạo nội dung biên bản</span>
                </>
              )}
            </button>
          </div>

          {/* 3-STAGE PROGRESS STEPPER */}
          {isAnalyzing && (
            <div className="rounded-2xl border border-blue-200 bg-white p-5 shadow-sm space-y-4">
              <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
                {[
                  {
                    stage: 1,
                    title: "1. Đang tải file âm thanh lên",
                    sub: `${uploadPercent}% hoàn tất`,
                  },
                  {
                    stage: 2,
                    title: "2. AI đang nghe & phân tích nội dung",
                    sub: "Lọc nhiễu, nhận diện & dịch song ngữ",
                  },
                  {
                    stage: 3,
                    title: "3. Đang định dạng & điền vào file Word",
                    sub: "Cập nhật bảng biểu & cấu trúc .docx",
                  },
                ].map((s) => {
                  const isDone = currentStage > s.stage;
                  const isCurrent = currentStage === s.stage;
                  return (
                    <div
                      key={s.stage}
                      className={`flex items-center gap-3 rounded-xl border p-3 ${
                        isCurrent
                          ? "border-blue-300 bg-blue-50/70"
                          : isDone
                          ? "border-emerald-200 bg-emerald-50/50"
                          : "border-slate-100 bg-slate-50/60 opacity-60"
                      }`}
                    >
                      <div
                        className={`flex h-8 w-8 shrink-0 items-center justify-center rounded-full text-xs font-bold ${
                          isCurrent
                            ? "bg-blue-600 text-white"
                            : isDone
                            ? "bg-emerald-600 text-white"
                            : "bg-slate-200 text-slate-600"
                        }`}
                      >
                        {isDone ? (
                          <Check className="h-4 w-4" />
                        ) : isCurrent ? (
                          <Loader2 className="h-4 w-4 animate-spin" />
                        ) : (
                          s.stage
                        )}
                      </div>
                      <div className="min-w-0">
                        <p className="truncate text-xs font-semibold text-slate-900">
                          {s.title}
                        </p>
                        <p className="truncate text-[11px] text-slate-500">{s.sub}</p>
                      </div>
                    </div>
                  );
                })}
              </div>

              {/* Progress bar */}
              <div className="space-y-1.5">
                <div className="h-2 w-full overflow-hidden rounded-full bg-slate-100">
                  <div
                    className="h-full rounded-full bg-blue-600 transition-all duration-300"
                    style={{
                      width:
                        currentStage === 1
                          ? `${Math.max(8, uploadPercent * 0.4)}%`
                          : currentStage === 2
                          ? "75%"
                          : "96%",
                    }}
                  />
                </div>
                <p className="text-xs font-medium text-blue-700">{analysisStepText}</p>
              </div>
            </div>
          )}
        </section>

        {/* SECTION 2: PREVIEW, SPEAKER RENAME, DYNAMIC TABLES & BILINGUAL CONTENT EDITING */}
        {hasResult && (
          <section
            ref={resultsSectionRef}
            className="space-y-6 pt-4 border-t border-slate-200"
          >
            <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
              <div>
                <h2 className="text-lg font-bold text-slate-900 flex items-center gap-2">
                  <span className="flex h-6 w-6 items-center justify-center rounded-full bg-emerald-600 text-xs font-bold text-white">
                    2
                  </span>
                  Kiểm tra &amp; Chỉnh sửa Toàn diện trước khi xuất file Word (.docx)
                </h2>
                <p className="mt-0.5 text-xs text-slate-500">
                  Chỉnh sửa tên người nói hàng loạt, thêm/bớt dòng trong Bảng Thành phần tham dự &amp; Bảng Công việc, và tinh chỉnh nội dung song ngữ.
                </p>
              </div>

              <button
                type="button"
                onClick={handleDownloadDocx}
                className="inline-flex items-center justify-center gap-2 rounded-xl bg-emerald-600 px-5 py-3 text-sm font-semibold text-white shadow-md shadow-emerald-600/20 transition hover:bg-emerald-700"
              >
                <Download className="h-4 w-4" />
                <span>Tải xuống Biên bản hoàn chỉnh (.docx)</span>
              </button>
            </div>

            {/* PART 1: QUICK SPEAKER RENAME TABLE */}
            <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
              <div className="mb-4 flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
                <div className="flex items-center gap-2.5">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-violet-50 text-violet-600">
                    <UserCheck className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-slate-900">
                      1. Bảng đổi tên nhanh người nói (Tự động cập nhật toàn bộ văn bản &amp; các bảng biểu)
                    </h3>
                    <p className="text-xs text-slate-500">
                      Khi bạn sửa tên một người nói tại đây (VD: đổi &ldquo;Thành viên 1&rdquo; thành &ldquo;Anh Trần Văn Dũng / 陈文勇&rdquo;), hệ thống tự động thay thế trên toàn bộ biên bản và các bảng bên dưới.
                    </p>
                  </div>
                </div>

                {lastReplaceNotice && (
                  <span className="inline-flex items-center gap-1.5 rounded-lg bg-violet-50 px-3 py-1 text-xs font-medium text-violet-700 ring-1 ring-inset ring-violet-200">
                    <Sparkles className="h-3.5 w-3.5" />
                    {lastReplaceNotice}
                  </span>
                )}
              </div>

              {speakers.length > 0 ? (
                <div className="overflow-x-auto rounded-xl border border-slate-200">
                  <table className="min-w-full divide-y divide-slate-200 text-left text-sm">
                    <thead className="bg-slate-50 text-xs font-semibold uppercase tracking-wider text-slate-600">
                      <tr>
                        <th className="px-4 py-3 w-28">Mã ID</th>
                        <th className="px-4 py-3 w-80">
                          Tên / Nhãn người nói (Sửa để thay thế hàng loạt)
                        </th>
                        <th className="px-4 py-3">
                          Đặc điểm nhận diện &amp; Bằng chứng phát biểu
                        </th>
                        <th className="px-4 py-3 w-36 text-center">Tần suất xuất hiện</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 bg-white">
                      {speakers.map((speaker) => {
                        const occurrences = countOccurrencesAll(speaker.appliedLabel);
                        return (
                          <tr key={speaker.id} className="hover:bg-slate-50/70 transition">
                            <td className="px-4 py-2.5 align-middle">
                              <span className="inline-flex items-center rounded-md bg-slate-100 px-2 py-1 font-mono text-xs font-medium text-slate-700">
                                {speaker.id}
                              </span>
                            </td>
                            <td className="px-4 py-2.5 align-middle">
                              <div className="relative">
                                <input
                                  type="text"
                                  value={speaker.label}
                                  onFocus={() => handleSpeakerFocus(speaker)}
                                  onChange={(e) =>
                                    handleSpeakerNameChange(speaker.id, e.target.value)
                                  }
                                  onBlur={() => handleSpeakerBlur(speaker.id)}
                                  placeholder="Nhập tên người nói..."
                                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-1.5 pr-8 text-sm font-medium text-slate-900 shadow-sm transition focus:border-violet-600 focus:outline-none focus:ring-2 focus:ring-violet-500/20"
                                />
                                <Edit3 className="pointer-events-none absolute right-2.5 top-2.5 h-3.5 w-3.5 text-slate-400" />
                              </div>
                            </td>
                            <td className="px-4 py-2.5 align-middle text-xs leading-relaxed text-slate-600">
                              {speaker.evidence}
                            </td>
                            <td className="px-4 py-2.5 align-middle text-center">
                              <span
                                className={`inline-flex items-center rounded-full px-2.5 py-0.5 text-xs font-medium ${
                                  occurrences > 0
                                    ? "bg-violet-50 text-violet-700 ring-1 ring-inset ring-violet-200"
                                    : "bg-slate-100 text-slate-500"
                                }`}
                              >
                                {occurrences} vị trí
                              </span>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              ) : (
                <p className="text-xs text-slate-500">Không có danh sách người nói.</p>
              )}
            </div>

            {/* PART 2: DYNAMIC ATTENDEES TABLE EDITOR (Bảng Thành phần tham dự / 参会人员表) */}
            <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
              <div className="mb-4 flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
                <div className="flex items-center gap-2.5">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-emerald-50 text-emerald-600">
                    <Table2 className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-slate-900">
                      2. Bảng Thành phần tham dự / 参会人员名单 ({attendees.length} dòng)
                    </h3>
                    <p className="text-xs text-slate-500">
                      Hệ thống tự động thêm/bớt số dòng trong bảng của file Word (.docx) gốc cho khớp với danh sách dưới đây.
                    </p>
                  </div>
                </div>

                <button
                  type="button"
                  onClick={() => {
                    speakerEditSnapshotRef.current = null;
                    setAttendees((prev) => [
                      ...prev,
                      {
                        stt: String(prev.length + 1),
                        name: "",
                        roleAndDept: "",
                        note: "Tham dự / 参会",
                      },
                    ]);
                  }}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-1.5 text-xs font-semibold text-emerald-700 transition hover:bg-emerald-100"
                >
                  <Plus className="h-3.5 w-3.5" />
                  Thêm thành viên
                </button>
              </div>

              <div className="overflow-x-auto rounded-xl border border-slate-200">
                <table className="min-w-full divide-y divide-slate-200 text-left text-sm">
                  <thead className="bg-slate-50 text-xs font-semibold text-slate-600">
                    <tr>
                      <th className="px-3 py-2.5 w-16 text-center">STT / 序号</th>
                      <th className="px-3 py-2.5 w-64">Họ và tên / 姓名</th>
                      <th className="px-3 py-2.5">Chức vụ &amp; Bộ phận / 职位与部门</th>
                      <th className="px-3 py-2.5 w-48">Ghi chú / 备注</th>
                      <th className="px-3 py-2.5 w-14 text-center">Xóa</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 bg-white">
                    {attendees.map((row, idx) => (
                      <tr key={idx} className="hover:bg-slate-50/60">
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={row.stt}
                            onChange={(e) => {
                              const val = e.target.value;
                              setAttendees((prev) =>
                                prev.map((r, i) => (i === idx ? { ...r, stt: val } : r))
                              );
                            }}
                            className="w-full rounded border border-slate-200 px-2 py-1 text-center text-xs"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={row.name}
                            onChange={(e) => {
                              const val = e.target.value;
                              setAttendees((prev) =>
                                prev.map((r, i) => (i === idx ? { ...r, name: val } : r))
                              );
                            }}
                            placeholder="Tên Việt / 中文姓名"
                            className="w-full rounded border border-slate-200 px-2.5 py-1 text-xs font-medium"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={row.roleAndDept}
                            onChange={(e) => {
                              const val = e.target.value;
                              setAttendees((prev) =>
                                prev.map((r, i) =>
                                  i === idx ? { ...r, roleAndDept: val } : r
                                )
                              );
                            }}
                            placeholder="Chức vụ - Bộ phận / 职位与部门"
                            className="w-full rounded border border-slate-200 px-2.5 py-1 text-xs"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={row.note}
                            onChange={(e) => {
                              const val = e.target.value;
                              setAttendees((prev) =>
                                prev.map((r, i) => (i === idx ? { ...r, note: val } : r))
                              );
                            }}
                            placeholder="Chủ trì / 主持..."
                            className="w-full rounded border border-slate-200 px-2.5 py-1 text-xs"
                          />
                        </td>
                        <td className="px-3 py-2 text-center">
                          <button
                            type="button"
                            onClick={() =>
                              setAttendees((prev) =>
                                prev
                                  .filter((_, i) => i !== idx)
                                  .map((r, newIdx) => ({ ...r, stt: String(newIdx + 1) }))
                              )
                            }
                            className="rounded p-1 text-slate-400 hover:bg-rose-50 hover:text-rose-600"
                          >
                            <Trash2 className="h-4 w-4" />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            {/* PART 3: CONTENT SECTIONS / TEMPLATE VARIABLES (Song ngữ Việt - Trung) */}
            <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
              <div className="mb-4 flex items-center justify-between">
                <div className="flex items-center gap-2.5">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-blue-50 text-blue-600">
                    <Edit3 className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-slate-900">
                      3. Các mục Nội dung Biên bản &amp; Ý kiến Bộ phận ({editableSections.length} mục)
                    </h3>
                    <p className="text-xs text-slate-500">
                      Tiêu đề mục lớn trình bày <code className="font-mono text-indigo-700">Tiếng Việt / 中文</code>; các ý gạch đầu dòng theo cặp dòng trên Tiếng Việt, dòng dưới Tiếng Trung.
                    </p>
                  </div>
                </div>
              </div>

              <div className="space-y-4">
                {editableSections.map((sec, index) => (
                  <div
                    key={sec.id}
                    className="rounded-xl border border-slate-200/90 bg-slate-50/50 p-4 transition hover:border-slate-300"
                  >
                    <div className="mb-2 flex items-center justify-between">
                      <label
                        htmlFor={`field-${sec.id}`}
                        className="flex items-center gap-2 text-xs font-semibold text-slate-800"
                      >
                        <span className="flex h-5 w-5 items-center justify-center rounded-md bg-blue-100 text-[11px] font-bold text-blue-700">
                          {index + 1}
                        </span>
                        <span>{sec.label}</span>
                        <span className="rounded bg-indigo-50 px-1.5 py-0.5 font-mono text-[11px] text-indigo-700">
                          {sec.id}
                        </span>
                      </label>
                      <span className="text-[11px] text-slate-400">
                        {(fields[sec.id] || "").length} ký tự
                      </span>
                    </div>

                    <AutoResizeTextarea
                      id={`field-${sec.id}`}
                      value={fields[sec.id] || ""}
                      onChange={(newVal) => handleFieldChange(sec.id, newVal)}
                      placeholder={sec.placeholder || `Nhập nội dung cho ${sec.label}...`}
                    />
                  </div>
                ))}
              </div>
            </div>

            {/* PART 4: DYNAMIC ACTION ITEMS TABLE EDITOR (Bảng Công việc cần thực hiện / 待办事项表) */}
            <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
              <div className="mb-4 flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
                <div className="flex items-center gap-2.5">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-indigo-50 text-indigo-600">
                    <ListChecks className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-slate-900">
                      4. Bảng Công việc cần thực hiện / 待办事项与工作分配表 ({actionItems.length} đầu việc)
                    </h3>
                    <p className="text-xs text-slate-500">
                      Trình bày song ngữ Bộ phận phụ trách, Nội dung thực hiện và Thời hạn. Tự động co giãn dòng trong bảng Word khi xuất file.
                    </p>
                  </div>
                </div>

                <button
                  type="button"
                  onClick={() => {
                    speakerEditSnapshotRef.current = null;
                    setActionItems((prev) => [
                      ...prev,
                      {
                        stt: String(prev.length + 1),
                        department: "",
                        taskContent: "",
                        deadline: "",
                        note: "",
                      },
                    ]);
                  }}
                  className="inline-flex items-center gap-1.5 rounded-lg border border-indigo-200 bg-indigo-50 px-3 py-1.5 text-xs font-semibold text-indigo-700 transition hover:bg-indigo-100"
                >
                  <Plus className="h-3.5 w-3.5" />
                  Thêm công việc
                </button>
              </div>

              <div className="overflow-x-auto rounded-xl border border-slate-200">
                <table className="min-w-full divide-y divide-slate-200 text-left text-sm">
                  <thead className="bg-slate-50 text-xs font-semibold text-slate-600">
                    <tr>
                      <th className="px-3 py-2.5 w-14 text-center">STT</th>
                      <th className="px-3 py-2.5 w-56">Bộ phận phụ trách / 负责部门</th>
                      <th className="px-3 py-2.5">Nội dung thực hiện / 工作内容 (Việt - Trung)</th>
                      <th className="px-3 py-2.5 w-40">Thời hạn / 完成期限</th>
                      <th className="px-3 py-2.5 w-44">Ghi chú / 备注</th>
                      <th className="px-3 py-2.5 w-12 text-center">Xóa</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 bg-white">
                    {actionItems.map((item, idx) => (
                      <tr key={idx} className="hover:bg-slate-50/60 align-top">
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={item.stt}
                            onChange={(e) => {
                              const val = e.target.value;
                              setActionItems((prev) =>
                                prev.map((r, i) => (i === idx ? { ...r, stt: val } : r))
                              );
                            }}
                            className="w-full rounded border border-slate-200 px-2 py-1 text-center text-xs"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <textarea
                            rows={2}
                            value={item.department}
                            onChange={(e) => {
                              const val = e.target.value;
                              setActionItems((prev) =>
                                prev.map((r, i) =>
                                  i === idx ? { ...r, department: val } : r
                                )
                              );
                            }}
                            placeholder="Bộ phận / 负责部门"
                            className="w-full rounded border border-slate-200 px-2.5 py-1 text-xs font-medium"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <textarea
                            rows={2}
                            value={item.taskContent}
                            onChange={(e) => {
                              const val = e.target.value;
                              setActionItems((prev) =>
                                prev.map((r, i) =>
                                  i === idx ? { ...r, taskContent: val } : r
                                )
                              );
                            }}
                            placeholder="Dòng 1: Tiếng Việt&#10;Dòng 2: 中文翻译"
                            className="w-full rounded border border-slate-200 px-2.5 py-1 text-xs leading-relaxed"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={item.deadline}
                            onChange={(e) => {
                              const val = e.target.value;
                              setActionItems((prev) =>
                                prev.map((r, i) =>
                                  i === idx ? { ...r, deadline: val } : r
                                )
                              );
                            }}
                            placeholder="18/11/2026"
                            className="w-full rounded border border-slate-200 px-2.5 py-1 text-xs"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={item.note}
                            onChange={(e) => {
                              const val = e.target.value;
                              setActionItems((prev) =>
                                prev.map((r, i) => (i === idx ? { ...r, note: val } : r))
                              );
                            }}
                            placeholder="Ghi chú / 备注"
                            className="w-full rounded border border-slate-200 px-2.5 py-1 text-xs"
                          />
                        </td>
                        <td className="px-3 py-2 text-center">
                          <button
                            type="button"
                            onClick={() =>
                              setActionItems((prev) =>
                                prev
                                  .filter((_, i) => i !== idx)
                                  .map((r, newIdx) => ({ ...r, stt: String(newIdx + 1) }))
                              )
                            }
                            className="rounded p-1 text-slate-400 hover:bg-rose-50 hover:text-rose-600"
                          >
                            <Trash2 className="h-4 w-4" />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              {/* Bottom Sticky Export Callout */}
              <div className="mt-6 flex flex-col items-center justify-between gap-4 rounded-xl border border-emerald-200 bg-emerald-50/70 p-4 sm:flex-row">
                <div className="flex items-center gap-2.5 text-xs text-emerald-900">
                  <Info className="h-4 w-4 shrink-0 text-emerald-600" />
                  <span>
                    Giữ nguyên 100% Header, Logo, Font chữ, khung bảng của file{" "}
                    <strong className="font-semibold">{docxFile?.name}</strong> và tự động co giãn số dòng bảng biểu.
                  </span>
                </div>

                <button
                  type="button"
                  onClick={handleDownloadDocx}
                  className="inline-flex w-full sm:w-auto shrink-0 items-center justify-center gap-2 rounded-xl bg-emerald-600 px-6 py-3 text-sm font-semibold text-white shadow-md shadow-emerald-600/20 transition hover:bg-emerald-700"
                >
                  <Download className="h-4 w-4" />
                  <span>Tải xuống Biên bản hoàn chỉnh (.docx)</span>
                </button>
              </div>
            </div>
          </section>
        )}
      </main>

      <footer className="mt-12 border-t border-slate-200 bg-white py-4">
        <div className="mx-auto flex max-w-7xl flex-col items-center justify-between gap-2 px-4 text-xs text-slate-500 sm:flex-row sm:px-6 lg:px-8">
          <p>
            SmartMinutes AI — Đa mô hình (Gemini / OpenAI / Claude / OpenRouter) &amp; Song ngữ Việt - Trung chuẩn Văn phòng / Nhà máy
          </p>
          <p>Hỗ trợ file ghi âm 8–9 tiếng (2GB) &amp; thích ứng mọi mẫu Word (.docx)</p>
        </div>
      </footer>
    </div>
  );
}
