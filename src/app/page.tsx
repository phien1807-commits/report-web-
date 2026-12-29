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
  FileCheck2,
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
  Zap,
  AlertTriangle,
} from "lucide-react";
import { saveAs } from "file-saver";
import {
  analyzeDocxStructure,
  generateSmartDocx,
  createCompanyAdaptiveSampleDocx,
  AttendeeRow,
  ActionItemRow,
  DocxStructureAnalysis,
  ADAPTIVE_DEFAULT_SECTIONS,
} from "@/lib/docx-utils";
import {
  fetchProviderModelsClient,
  analyzeAudioClient,
  DEFAULT_GEMINI_MODELS,
  DEFAULT_GROQ_MODELS,
  type ProviderId,
  type ProcessingMode,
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

const PROCESSING_MODES: {
  id: ProcessingMode;
  shortLabel: string;
  fullLabel: string;
}[] = [
  {
    id: "hybrid",
    shortLabel: "Hybrid Siêu tốc",
    fullLabel:
      "Hybrid Siêu tốc (Khuyên dùng): Groq Whisper nghe băng + Gemini tổng hợp",
  },
  {
    id: "gemini-only",
    shortLabel: "Chỉ Gemini",
    fullLabel: "Chỉ dùng Google Gemini",
  },
  {
    id: "groq-only",
    shortLabel: "Chỉ Groq",
    fullLabel: "Chỉ dùng Groq (Whisper + LLM)",
  },
];

const ALLOWED_AUDIO_EXTENSIONS = [".mp3", ".m4a", ".wav", ".ogg", ".mp4"];

const STORAGE_KEYS = {
  API_KEYS_MAP: "smart_minutes_api_keys_v3",
  LEGACY_API_KEYS_MAP: "smart_minutes_api_keys_v2",
  PROCESSING_MODE: "smart_minutes_processing_mode",
  GEMINI_MODEL: "smart_minutes_gemini_model",
  GROQ_MODEL: "smart_minutes_groq_model",
  PROVIDER_MODELS: "smart_minutes_provider_models_v3",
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
    if (typeof CSS !== "undefined" && CSS.supports("field-sizing", "content")) {
      return;
    }
    el.style.height = "auto";
    el.style.height = `${Math.max(96, el.scrollHeight + 4)}px`;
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
      className="auto-grow-textarea resize-none rounded-lg border border-stone-200 bg-white px-3.5 py-2.5 text-sm leading-relaxed text-stone-800 placeholder:text-stone-400 transition focus:border-stone-500 focus:outline-none focus:ring-2 focus:ring-stone-900/10"
    />
  );
}

export default function HomePage() {
  // Mode, Models & API Keys
  const [processingMode, setProcessingMode] = useState<ProcessingMode>("hybrid");
  const [geminiModel, setGeminiModel] = useState<string>("gemini-2.5-flash");
  const [groqModel, setGroqModel] = useState<string>("qwen/qwen3-32b");
  const [providerModels, setProviderModels] = useState<
    Record<ProviderId, ModelOption[]>
  >({
    gemini: DEFAULT_GEMINI_MODELS,
    groq: DEFAULT_GROQ_MODELS,
  });

  const [apiKeys, setApiKeys] = useState<Record<ProviderId, string>>({
    gemini: "",
    groq: "",
  });
  const [showKeyModal, setShowKeyModal] = useState<boolean>(false);
  const [visibleKeyFields, setVisibleKeyFields] = useState<
    Record<ProviderId, boolean>
  >({
    gemini: false,
    groq: false,
  });
  const settingsDialogRef = useRef<HTMLDialogElement | null>(null);
  const pressedOutsideDialogRef = useRef<boolean>(false);

  const [isRefreshingModels, setIsRefreshingModels] = useState<boolean>(false);
  const [modelStatusMsg, setModelStatusMsg] = useState<{
    type: "success" | "error";
    text: string;
  } | null>(null);
  const [isHydrated, setIsHydrated] = useState<boolean>(false);

  // Zone 1: Audio file
  const [audioFile, setAudioFile] = useState<File | null>(null);
  const [audioPreviewUrl, setAudioPreviewUrl] = useState<string | null>(null);
  const [isDraggingAudio, setIsDraggingAudio] = useState<boolean>(false);
  const audioInputRef = useRef<HTMLInputElement | null>(null);

  // Zone 2: Word (.docx) template
  const [docxFile, setDocxFile] = useState<File | null>(null);
  const [docxBuffer, setDocxBuffer] = useState<ArrayBuffer | null>(null);
  const [docxStructure, setDocxStructure] =
    useState<DocxStructureAnalysis | null>(null);
  const [isDraggingDocx, setIsDraggingDocx] = useState<boolean>(false);
  const docxInputRef = useRef<HTMLInputElement | null>(null);

  // Zone 3: Personnel Context & Notes
  const [contextNotes, setContextNotes] = useState<string>("");

  // Zone 4: Detail Level & Output Language
  const [detailLevel, setDetailLevel] = useState<DetailLevel>("standard");
  const [outputLanguage, setOutputLanguage] = useState<OutputLanguage>("vi-zh");

  // 3-Stage Analysis Progress State
  const [isAnalyzing, setIsAnalyzing] = useState<boolean>(false);
  const [currentStage, setCurrentStage] = useState<1 | 2 | 3>(1);
  const [stagePercent, setStagePercent] = useState<number>(0);
  const [analysisStepText, setAnalysisStepText] = useState<string>("");
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [successMessage, setSuccessMessage] = useState<string | null>(null);

  // Results & Editor State
  const [hasResult, setHasResult] = useState<boolean>(false);
  const [isDemoResult, setIsDemoResult] = useState<boolean>(false);
  const [speakers, setSpeakers] = useState<SpeakerItem[]>([]);
  const [attendees, setAttendees] = useState<AttendeeRow[]>([]);
  const [actionItems, setActionItems] = useState<ActionItemRow[]>([]);
  const [fields, setFields] = useState<Record<string, string>>({});
  const [lastReplaceNotice, setLastReplaceNotice] = useState<string | null>(null);

  const speakerEditSnapshotRef = useRef<{
    speakerId: string;
    sourceLabel: string;
    baseFields: Record<string, string>;
    baseAttendees: AttendeeRow[];
    baseActionItems: ActionItemRow[];
  } | null>(null);

  const resultsSectionRef = useRef<HTMLDivElement | null>(null);

  // Hydrate settings from localStorage
  useEffect(() => {
    try {
      const legacyGeminiKey =
        localStorage.getItem("smart_minutes_gemini_api_key") || "";
      const legacyV2 = localStorage.getItem(STORAGE_KEYS.LEGACY_API_KEYS_MAP);
      const savedV3 = localStorage.getItem(STORAGE_KEYS.API_KEYS_MAP);

      let loadedGemini = legacyGeminiKey;
      let loadedGroq = "";

      if (legacyV2) {
        try {
          const parsedV2 = JSON.parse(legacyV2);
          if (parsedV2?.gemini) loadedGemini = parsedV2.gemini;
        } catch {
          // Ignore malformed legacy storage
        }
      }
      if (savedV3) {
        const parsedV3 = JSON.parse(savedV3);
        if (typeof parsedV3?.gemini === "string") loadedGemini = parsedV3.gemini;
        if (typeof parsedV3?.groq === "string") loadedGroq = parsedV3.groq;
      }

      setApiKeys({ gemini: loadedGemini, groq: loadedGroq });

      const savedMode = localStorage.getItem(
        STORAGE_KEYS.PROCESSING_MODE
      ) as ProcessingMode | null;
      if (
        savedMode &&
        ["hybrid", "gemini-only", "groq-only"].includes(savedMode)
      ) {
        setProcessingMode(savedMode);
      }

      const savedGemModel = localStorage.getItem(STORAGE_KEYS.GEMINI_MODEL);
      if (savedGemModel) setGeminiModel(savedGemModel);

      const savedGroqModel = localStorage.getItem(STORAGE_KEYS.GROQ_MODEL);
      if (savedGroqModel) setGroqModel(savedGroqModel);

      const savedModelsMap = localStorage.getItem(STORAGE_KEYS.PROVIDER_MODELS);
      if (savedModelsMap) {
        const parsedMap = JSON.parse(savedModelsMap);
        if (parsedMap && typeof parsedMap === "object") {
          setProviderModels({
            gemini:
              Array.isArray(parsedMap.gemini) && parsedMap.gemini.length > 0
                ? parsedMap.gemini
                : DEFAULT_GEMINI_MODELS,
            groq:
              Array.isArray(parsedMap.groq) && parsedMap.groq.length > 0
                ? parsedMap.groq
                : DEFAULT_GROQ_MODELS,
          });
        }
      }

      const savedNotes = localStorage.getItem(STORAGE_KEYS.CONTEXT_NOTES);
      if (savedNotes) setContextNotes(savedNotes);

      const savedDetail = localStorage.getItem(
        STORAGE_KEYS.DETAIL_LEVEL
      ) as DetailLevel | null;
      if (
        savedDetail &&
        ["concise", "standard", "detailed"].includes(savedDetail)
      ) {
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

  // Auto-load built-in company sample .docx on first visit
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

  // Sync native <dialog> open/close state
  useEffect(() => {
    const dialog = settingsDialogRef.current;
    if (!dialog) return;
    if (showKeyModal && !dialog.open) {
      dialog.showModal();
    } else if (!showKeyModal && dialog.open) {
      dialog.close();
    }
  }, [showKeyModal]);

  // Persist settings to localStorage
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
      localStorage.setItem(STORAGE_KEYS.PROCESSING_MODE, processingMode);
      localStorage.setItem(STORAGE_KEYS.GEMINI_MODEL, geminiModel);
      localStorage.setItem(STORAGE_KEYS.GROQ_MODEL, groqModel);
      localStorage.setItem(
        STORAGE_KEYS.PROVIDER_MODELS,
        JSON.stringify(providerModels)
      );
      localStorage.setItem(STORAGE_KEYS.CONTEXT_NOTES, contextNotes);
      localStorage.setItem(STORAGE_KEYS.DETAIL_LEVEL, detailLevel);
      localStorage.setItem(STORAGE_KEYS.OUTPUT_LANGUAGE, outputLanguage);
    } catch {
      // Ignore
    }
  }, [
    processingMode,
    geminiModel,
    groqModel,
    providerModels,
    contextNotes,
    detailLevel,
    outputLanguage,
    isHydrated,
  ]);

  useEffect(() => {
    return () => {
      if (audioPreviewUrl) URL.revokeObjectURL(audioPreviewUrl);
    };
  }, [audioPreviewUrl]);

  const activeSynthesisProvider: ProviderId =
    processingMode === "groq-only" ? "groq" : "gemini";
  const activeModelId =
    activeSynthesisProvider === "groq" ? groqModel : geminiModel;
  const activeModelList = providerModels[activeSynthesisProvider];

  const hasGeminiKey = Boolean(apiKeys.gemini.trim());
  const hasGroqKey = Boolean(apiKeys.groq.trim());

  const isModeKeysReady =
    processingMode === "hybrid"
      ? hasGeminiKey && hasGroqKey
      : processingMode === "gemini-only"
      ? hasGeminiKey
      : hasGroqKey;

  const needsGroqKeyReminder = processingMode === "hybrid" && !hasGroqKey;

  const handleSaveApiKeysModal = () => {
    try {
      localStorage.setItem(STORAGE_KEYS.API_KEYS_MAP, JSON.stringify(apiKeys));
      setModelStatusMsg({
        type: "success",
        text: "Đã lưu API Keys vào trình duyệt.",
      });
      setShowKeyModal(false);
    } catch {
      setModelStatusMsg({
        type: "error",
        text: "Không thể lưu vào localStorage của trình duyệt.",
      });
    }
  };

  const handleRefreshModels = async () => {
    setModelStatusMsg(null);
    setIsRefreshingModels(true);
    try {
      const targetProvider = activeSynthesisProvider;
      const fetched = await fetchProviderModelsClient(
        targetProvider,
        apiKeys[targetProvider] || ""
      );
      if (fetched.length > 0) {
        setProviderModels((prev) => ({
          ...prev,
          [targetProvider]: fetched,
        }));
        const currentSelected =
          targetProvider === "groq" ? groqModel : geminiModel;
        if (!fetched.some((m) => m.id === currentSelected)) {
          if (targetProvider === "groq") setGroqModel(fetched[0].id);
          else setGeminiModel(fetched[0].id);
        }
        setModelStatusMsg({
          type: "success",
          text: `Đã cập nhật ${fetched.length} model cho ${
            targetProvider === "groq" ? "Groq" : "Gemini"
          }.`,
        });
      }
    } catch (err: unknown) {
      setModelStatusMsg({
        type: "error",
        text:
          err instanceof Error ? err.message : "Không thể tải danh sách model.",
      });
    } finally {
      setIsRefreshingModels(false);
    }
  };

  const handleAudioSelect = (file: File | null) => {
    setErrorMessage(null);
    if (!file) return;

    const ext = "." + (file.name.split(".").pop()?.toLowerCase() || "");
    if (!ALLOWED_AUDIO_EXTENSIONS.includes(ext)) {
      setErrorMessage(
        `Định dạng "${ext}" chưa được hỗ trợ. Chọn file: ${ALLOWED_AUDIO_EXTENSIONS.join(", ")}.`
      );
      return;
    }

    const maxBytes = 2 * 1024 * 1024 * 1024;
    if (file.size > maxBytes) {
      setErrorMessage("Dung lượng file vượt quá giới hạn 2GB.");
      return;
    }

    if (audioPreviewUrl) URL.revokeObjectURL(audioPreviewUrl);
    setAudioFile(file);
    setAudioPreviewUrl(URL.createObjectURL(file));
  };

  const handleDocxSelect = async (file: File | null) => {
    setErrorMessage(null);
    if (!file) return;

    const ext = "." + (file.name.split(".").pop()?.toLowerCase() || "");
    if (ext !== ".docx") {
      setErrorMessage(`File mẫu phải có đuôi .docx (bạn đã chọn "${ext}").`);
      return;
    }

    try {
      const buffer = await file.arrayBuffer();
      const struct = analyzeDocxStructure(buffer);
      setDocxFile(file);
      setDocxBuffer(buffer);
      setDocxStructure(struct);
    } catch (err: unknown) {
      setErrorMessage(
        err instanceof Error
          ? err.message
          : "Không thể đọc cấu trúc file Word (.docx)."
      );
      setDocxFile(null);
      setDocxBuffer(null);
      setDocxStructure(null);
    }
  };

  const handleUseBuiltInDocx = (alsoDownload = false) => {
    setErrorMessage(null);
    try {
      const sample = createCompanyAdaptiveSampleDocx();
      const virtualFile = new File([sample.blob], sample.fileName, {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      });
      const struct = analyzeDocxStructure(sample.arrayBuffer);
      setDocxFile(virtualFile);
      setDocxBuffer(sample.arrayBuffer);
      setDocxStructure(struct);

      if (alsoDownload) {
        saveAs(sample.blob, sample.fileName);
      }
    } catch (err: unknown) {
      setErrorMessage(
        err instanceof Error
          ? err.message
          : "Không thể khởi tạo file mẫu .docx."
      );
    }
  };

  const handleAnalyze = async () => {
    setErrorMessage(null);
    setSuccessMessage(null);
    setLastReplaceNotice(null);

    if (!isModeKeysReady) {
      const missingMsg =
        processingMode === "hybrid"
          ? !hasGroqKey && !hasGeminiKey
            ? "Chế độ Hybrid cần cả Groq API Key và Gemini API Key."
            : !hasGroqKey
            ? "Chế độ Hybrid cần Groq API Key (gsk_...) để gỡ băng tốc độ cao."
            : "Chế độ Hybrid cần Gemini API Key để tổng hợp biên bản."
          : processingMode === "gemini-only"
          ? "Nhập Gemini API Key trong Cài đặt trước khi tiếp tục."
          : "Nhập Groq API Key (gsk_...) trong Cài đặt trước khi tiếp tục.";
      setErrorMessage(missingMsg);
      setShowKeyModal(true);
      return;
    }

    if (!audioFile) {
      setErrorMessage("Chọn file ghi âm cuộc họp ở Vùng 1 trước khi chạy.");
      return;
    }

    if (!docxFile || !docxBuffer || !docxStructure) {
      setErrorMessage("Chọn file mẫu Word (.docx) ở Vùng 2 trước khi chạy.");
      return;
    }

    const activeVariables =
      docxStructure.mode === "template"
        ? docxStructure.variables
        : docxStructure.sections.map((s) => s.id);

    setIsAnalyzing(true);
    setCurrentStage(1);
    setStagePercent(6);
    setAnalysisStepText(
      `Đang chuẩn bị "${audioFile.name}" (${formatFileSize(audioFile.size)})...`
    );

    try {
      const responseData = await analyzeAudioClient({
        mode: processingMode,
        geminiModelId: geminiModel,
        groqModelId: groqModel,
        detailLevel,
        outputLanguage,
        contextNotes,
        rawStructureSummary: docxStructure.rawStructureSummary,
        variables: activeVariables,
        audioFile,
        apiKeys,
        onProgress: (stage, pct, text) => {
          setCurrentStage(stage);
          setStagePercent(pct);
          setAnalysisStepText(text);
        },
      });

      setCurrentStage(3);
      setStagePercent(100);

      const returnedSpeakers: SpeakerItem[] = responseData.speakers.map(
        (s, i) => {
          const lbl = String(s.label || `Người nói ${i + 1}`);
          return {
            id: String(s.id || `speaker_${i + 1}`),
            label: lbl,
            appliedLabel: lbl,
            evidence: String(s.evidence || "Phát biểu trong cuộc họp"),
          };
        }
      );

      const returnedFields: Record<string, string> = {};
      for (const v of activeVariables) {
        returnedFields[v] = responseData.fields[v] || "";
      }

      speakerEditSnapshotRef.current = null;
      setSpeakers(returnedSpeakers);
      setAttendees(responseData.attendees);
      setActionItems(responseData.actionItems);
      setFields(returnedFields);
      setHasResult(true);
      setIsDemoResult(false);

      const cacheNote = responseData.meta.usedCachedTranscript
        ? " (dùng lại bản gỡ băng đã lưu)"
        : responseData.meta.chunkCount > 1
        ? ` (${responseData.meta.chunkCount} đoạn)`
        : "";
      const fbSummary =
        responseData.meta.fallbackNotes.length > 0
          ? ` · Dự phòng: ${responseData.meta.fallbackNotes[0]}`
          : "";

      setSuccessMessage(
        `Đã tạo biên bản bằng ${responseData.meta.synthesisEngine}${cacheNote}${fbSummary}. Kiểm tra lại tên người nói và bảng biểu trước khi tải .docx.`
      );

      setTimeout(() => {
        resultsSectionRef.current?.scrollIntoView({
          behavior: "smooth",
          block: "start",
        });
      }, 120);
    } catch (err: unknown) {
      setErrorMessage(
        err instanceof Error
          ? err.message
          : "Không thể xử lý file âm thanh. Thử lại hoặc kiểm tra API Key."
      );
    } finally {
      setIsAnalyzing(false);
      setAnalysisStepText("");
    }
  };

  // Sample Demo Result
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
          "Giám đốc Nhà máy (厂长) — Chủ trì cuộc họp, chốt tiến độ giao hàng tháng 11",
      },
      {
        id: "speaker_2",
        label: "Chị Nguyễn Thị Hoa / 阮氏花",
        appliedLabel: "Chị Nguyễn Thị Hoa / 阮氏花",
        evidence:
          "Trợ lý Sản xuất (生产助理) — Thư ký cuộc họp, xác nhận đầu việc & thời hạn",
      },
      {
        id: "speaker_3",
        label: "Thành viên 1",
        appliedLabel: "Thành viên 1",
        evidence:
          "Trưởng xưởng Nhuộm (染整车间主管) — Báo cáo công suất 6 máy nhuộm cao áp & lò hơi số 2",
      },
      {
        id: "speaker_4",
        label: "Chị Lê Thị Lan / 黎氏兰",
        appliedLabel: "Chị Lê Thị Lan / 黎氏兰",
        evidence:
          "Trưởng bộ phận QC (品质部主管) — Báo cáo tỷ lệ đạt chuẩn màu vải Polyester",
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
        roleAndDept: "Trưởng xưởng Nhuộm / 染整车间主管",
        note: "Báo cáo / 汇报",
      },
      {
        stt: "4",
        name: "Chị Lê Thị Lan / 黎氏兰",
        roleAndDept: "Trưởng bộ phận QC / 品质部主管",
        note: "Tham dự / 参会",
      },
    ];

    const demoActionItems: ActionItemRow[] = [
      {
        stt: "1",
        department: "Xưởng Nhuộm (Thành viên 1)\n染整车间",
        taskContent:
          "Kiểm tra áp suất van hơi máy nhuộm số 4 và hoàn tất nhuộm bù 1.200m vải Polyester mã PO-2611.\n检查4号染色机蒸汽阀压力，并完成PO-2611涤纶面料1200米补染。",
        deadline: "18/11/2026",
        note: "Ưu tiên xuất hàng / 优先出货",
      },
      {
        stt: "2",
        department: "Bộ phận QC (Chị Lê Thị Lan / 黎氏兰)\n品质部",
        taskContent:
          "Đo lại độ bền màu giặt cho lô hàng 11B và gửi báo cáo kiểm nghiệm cho Ban Giám đốc.\n复测11B批次面料耐水洗色牢度，并向厂领导提交检验报告。",
        deadline: "19/11/2026",
        note: "Gửi trước 16:00 / 16点前提交",
      },
    ];

    const demoFields: Record<string, string> = {
      ten_cuoc_hop:
        "Họp Giao ban Tiến độ Sản xuất & Kiểm soát Chất lượng Tuần 46 / 第46周生产进度与品质管控例会",
      thoi_gian_dia_diem:
        "08:30 ngày 14/11/2026 · Phòng họp Nhà máy A / 2026年11月14日 08:30 · A厂会议室",
      chu_toa: "Ông Trương Vĩ / 张伟 — Giám đốc Nhà máy / 厂长",
      thu_ky: "Chị Nguyễn Thị Hoa / 阮氏花 — Trợ lý Sản xuất / 生产助理",
      noi_dung_thao_luan:
        "1. Tiến độ sản xuất đơn hàng tháng 11 / 11月份订单生产进度\n- Thành viên 1 báo cáo xưởng Nhuộm đã hoàn thành 95% sản lượng đơn PO-2611, còn tồn 1.200m do lệch ánh màu nhẹ ở mẻ số 4.\n  Thành viên 1报告染整车间已完成PO-2611订单95%的产量，第4缸因轻微色差尚余1200米待处理。\n- Chị Lê Thị Lan / 黎氏兰 xác nhận tỷ lệ hàng đạt chuẩn A toàn xưởng đạt 98.5%, vượt mục tiêu 0.5%.\n  黎氏兰确认全厂A级品率达98.5%，超出目标0.5%。",
      y_kien_bo_phan:
        "- Xưởng Nhuộm (Thành viên 1): Đề xuất bảo trì định kỳ lò hơi số 2 vào sáng Chủ nhật để ổn định nhiệt độ nhuộm.\n  染整车间：建议本周日上午对2号锅炉进行定期保养，以稳定染色温度。\n- Bộ phận QC (Chị Lê Thị Lan / 黎氏兰): Kiến nghị lưu thêm mẫu chuẩn ánh sáng D65 tại chuyền đóng gói.\n  品质部：建议在包装线增设D65标准光源对色样板。",
      ket_luan_chi_dao:
        "- Ông Trương Vĩ / 张伟 phê duyệt lịch bảo trì lò hơi số 2 vào sáng Chủ nhật và yêu cầu hoàn tất giao lô PO-2611 trước ngày 20/11.\n  张伟批准本周日上午保养2号锅炉的计划，并要求11月20日前完成PO-2611批次交货。",
    };

    const mappedFields: Record<string, string> = {};
    const targetKeys =
      currentStruct.mode === "template"
        ? currentStruct.variables
        : currentStruct.sections.map((s) => s.id);
    targetKeys.forEach((k) => {
      mappedFields[k] = demoFields[k] || "";
    });

    speakerEditSnapshotRef.current = null;
    setSpeakers(demoSpeakers);
    setAttendees(demoAttendees);
    setActionItems(demoActionItems);
    setFields(mappedFields);
    setHasResult(true);
    setIsDemoResult(true);
    setSuccessMessage(
      "Đang mở dữ liệu mẫu minh họa (Demo). Bạn có thể thử đổi tên \"Thành viên 1\" và tải thử file .docx."
    );

    setTimeout(() => {
      resultsSectionRef.current?.scrollIntoView({
        behavior: "smooth",
        block: "start",
      });
    }, 120);
  };

  // Count speaker label occurrences
  const countOccurrencesAll = useCallback(
    (needle: string): number => {
      const trimmed = needle.trim();
      if (!trimmed) return 0;
      let count = 0;
      const countInStr = (str: string) => {
        if (!str) return;
        let idx = 0;
        while ((idx = str.indexOf(trimmed, idx)) !== -1) {
          count++;
          idx += trimmed.length;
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

  const handleSpeakerFocus = (speaker: SpeakerItem) => {
    speakerEditSnapshotRef.current = {
      speakerId: speaker.id,
      sourceLabel: speaker.appliedLabel,
      baseFields: { ...fields },
      baseAttendees: attendees.map((a) => ({ ...a })),
      baseActionItems: actionItems.map((i) => ({ ...i })),
    };
  };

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
        `Đã thay ${replacedCount} vị trí "${trimmedSource}" → "${newLabel}".`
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

  const handleDownloadDocx = () => {
    setErrorMessage(null);
    if (!docxBuffer || !docxFile || !docxStructure) {
      setErrorMessage("Chưa có file mẫu Word (.docx) gốc để xuất.");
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
      saveAs(outputBlob, `${baseName}_${langSuffix}_${dateStr}.docx`);
    } catch (err: unknown) {
      setErrorMessage(
        err instanceof Error
          ? `Không thể xuất file Word: ${err.message}`
          : "Không thể xuất file Word (.docx)."
      );
    }
  };

  const editableSections =
    docxStructure?.mode === "template"
      ? docxStructure.variables.map((v) => ({
          id: v,
          label: `Trường biến {{${v}}}`,
          placeholder: `Nhập nội dung cho {{${v}}}...`,
        }))
      : docxStructure?.sections || ADAPTIVE_DEFAULT_SECTIONS;

  const activeModeMeta =
    PROCESSING_MODES.find((m) => m.id === processingMode) ||
    PROCESSING_MODES[0];

  const isPointerOutsideDialog = (
    e: React.PointerEvent<HTMLDialogElement>,
    dialog: HTMLDialogElement
  ) => {
    const r = dialog.getBoundingClientRect();
    return (
      e.clientX < r.left ||
      e.clientX > r.right ||
      e.clientY < r.top ||
      e.clientY > r.bottom
    );
  };

  return (
    <div className="min-h-screen flex flex-col bg-[#FAF9F6] text-stone-900">
      {/* TOP STUDIO HEADER */}
      <header className="sticky top-0 z-30 border-b border-stone-200/90 bg-[#FAF9F6]/90 backdrop-blur-md">
        <div className="mx-auto max-w-6xl px-4 py-3 sm:px-6">
          <div className="flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
            {/* Brand */}
            <div className="flex items-center gap-3">
              <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-xl bg-stone-900 text-stone-50 shadow-sm">
                <FileCheck2 className="h-4.5 w-4.5" />
              </div>
              <div className="min-w-0">
                <h1 className="text-[15px] font-semibold tracking-tight text-stone-900">
                  SmartMinutes AI
                </h1>
                <p className="text-xs text-stone-500 truncate">
                  Gỡ băng 2 tiếng · Biên bản Việt - Trung (.docx)
                </p>
              </div>
            </div>

            {/* Mode Switcher + Model Selector + Settings Gear */}
            <div className="flex flex-wrap items-center gap-2">
              {/* 3 Processing Modes */}
              <div
                role="radiogroup"
                aria-label="Chế độ xử lý âm thanh"
                className="inline-flex items-center rounded-lg border border-stone-200/90 bg-stone-100/90 p-0.5"
              >
                {PROCESSING_MODES.map((m) => {
                  const active = processingMode === m.id;
                  return (
                    <button
                      key={m.id}
                      type="button"
                      role="radio"
                      aria-checked={active}
                      title={m.fullLabel}
                      onClick={() => setProcessingMode(m.id)}
                      className={`inline-flex items-center gap-1 rounded-md px-2.5 py-1.5 text-xs font-medium transition ${
                        active
                          ? "bg-white text-stone-900 shadow-sm ring-1 ring-stone-200/80"
                          : "text-stone-600 hover:text-stone-900"
                      }`}
                    >
                      {m.id === "hybrid" && (
                        <Zap
                          className={`h-3 w-3 ${
                            active ? "text-amber-600" : "text-stone-400"
                          }`}
                        />
                      )}
                      <span>{m.shortLabel}</span>
                    </button>
                  );
                })}
              </div>

              {/* Active LLM Model Dropdown */}
              <div className="flex items-center gap-1">
                <select
                  value={activeModelId}
                  onChange={(e) => {
                    if (activeSynthesisProvider === "groq") {
                      setGroqModel(e.target.value);
                    } else {
                      setGeminiModel(e.target.value);
                    }
                  }}
                  aria-label={
                    activeSynthesisProvider === "groq"
                      ? "Chọn model Groq tổng hợp"
                      : "Chọn model Gemini tổng hợp"
                  }
                  className="h-8 max-w-[240px] sm:max-w-[260px] rounded-lg border border-stone-200 bg-white px-2.5 text-xs font-medium text-stone-800 transition focus:border-stone-500 focus:outline-none focus:ring-2 focus:ring-stone-900/10"
                >
                  {activeModelList.map((m) => (
                    <option key={m.id} value={m.id}>
                      {m.name}
                    </option>
                  ))}
                </select>

                <button
                  type="button"
                  onClick={handleRefreshModels}
                  disabled={isRefreshingModels}
                  title="Cập nhật danh sách model"
                  aria-label="Cập nhật danh sách model"
                  className="inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-lg border border-stone-200 bg-white text-stone-600 transition hover:border-stone-300 hover:text-stone-900 disabled:opacity-50"
                >
                  <RefreshCw
                    className={`h-3.5 w-3.5 ${
                      isRefreshingModels ? "animate-spin text-stone-900" : ""
                    }`}
                  />
                </button>
              </div>

              {/* Settings Gear Button */}
              <button
                type="button"
                onClick={() => setShowKeyModal(true)}
                className={`inline-flex h-8 shrink-0 items-center gap-1.5 rounded-lg border px-3 text-xs font-medium transition ${
                  isModeKeysReady
                    ? "border-stone-200 bg-white text-stone-700 hover:border-stone-300 hover:text-stone-900"
                    : "border-amber-300 bg-amber-50 text-amber-900 hover:bg-amber-100/80"
                }`}
              >
                <Settings className="h-3.5 w-3.5" />
                <span>API Keys</span>
                <span
                  className={`h-2 w-2 rounded-full ${
                    isModeKeysReady
                      ? "bg-emerald-500"
                      : "bg-amber-500 animate-pulse"
                  }`}
                />
              </button>
            </div>
          </div>

          {/* Inline Reminder when Hybrid is selected without Groq Key */}
          {needsGroqKeyReminder && (
            <div className="mt-2.5 flex flex-wrap items-center justify-between gap-2 rounded-lg border border-amber-200/90 bg-amber-50/90 px-3 py-2 text-xs text-amber-900">
              <div className="flex items-center gap-2">
                <AlertTriangle className="h-3.5 w-3.5 shrink-0 text-amber-600" />
                <span>
                  Chế độ <strong>Hybrid Siêu tốc</strong> cần{" "}
                  <strong>Groq API Key</strong> (<code>gsk_...</code>) để gỡ băng nhanh bằng Whisper.
                </span>
              </div>
              <button
                type="button"
                onClick={() => setShowKeyModal(true)}
                className="rounded-md bg-amber-900 px-2.5 py-1 text-[11px] font-medium text-amber-50 transition hover:bg-amber-950"
              >
                Nhập Groq Key
              </button>
            </div>
          )}

          {modelStatusMsg && (
            <div
              className={`mt-2 flex items-center justify-between rounded-lg border px-3 py-1.5 text-xs ${
                modelStatusMsg.type === "success"
                  ? "border-emerald-200 bg-emerald-50/90 text-emerald-800"
                  : "border-rose-200 bg-rose-50/90 text-rose-700"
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

      {/* NATIVE <dialog>: API KEYS SETTINGS MODAL */}
      <dialog
        ref={settingsDialogRef}
        aria-labelledby="api-keys-dialog-title"
        {...({ closedby: "any" } as Record<string, string>)}
        onClose={() => setShowKeyModal(false)}
        onPointerDown={(e) => {
          const dialog = settingsDialogRef.current;
          if (!dialog) return;
          pressedOutsideDialogRef.current = isPointerOutsideDialog(e, dialog);
        }}
        onPointerUp={(e) => {
          const dialog = settingsDialogRef.current;
          if (!dialog) return;
          if (
            pressedOutsideDialogRef.current &&
            isPointerOutsideDialog(e, dialog)
          ) {
            setShowKeyModal(false);
          }
          pressedOutsideDialogRef.current = false;
        }}
        className="w-full max-w-md rounded-2xl border border-stone-200 bg-white p-0 text-stone-900 shadow-2xl"
      >
        <div className="p-6">
          <div className="flex items-start justify-between gap-3 border-b border-stone-100 pb-4">
            <div className="flex items-center gap-2.5">
              <div className="flex h-9 w-9 items-center justify-center rounded-xl bg-stone-100 text-stone-800">
                <KeyRound className="h-4.5 w-4.5" />
              </div>
              <div>
                <h1
                  id="api-keys-dialog-title"
                  className="text-base font-semibold text-stone-900"
                >
                  Cài đặt API Keys
                </h1>
                <p className="text-xs text-stone-500">
                  Lưu trong{" "}
                  <code className="font-mono text-stone-700">localStorage</code>{" "}
                  trên máy bạn, gọi thẳng tới Groq và Google.
                </p>
              </div>
            </div>
            <button
              type="button"
              onClick={() => setShowKeyModal(false)}
              aria-label="Đóng cài đặt"
              className="rounded-lg p-1 text-stone-400 transition hover:bg-stone-100 hover:text-stone-700"
            >
              <X className="h-4.5 w-4.5" />
            </button>
          </div>

          <div className="mt-4 space-y-4">
            {/* Groq API Key */}
            <div className="space-y-1.5">
              <div className="flex items-center justify-between text-xs">
                <label
                  htmlFor="groq-key-input"
                  className="font-medium text-stone-800"
                >
                  Groq API Key{" "}
                  <span className="font-normal text-stone-500">
                    (Whisper gỡ băng &amp; LLM dự phòng)
                  </span>
                </label>
                <span
                  className={`rounded px-1.5 py-0.5 text-[10px] font-medium ${
                    hasGroqKey
                      ? "bg-emerald-50 text-emerald-700"
                      : "bg-stone-100 text-stone-500"
                  }`}
                >
                  {hasGroqKey ? "Đã lưu" : "Chưa có"}
                </span>
              </div>
              <div className="relative">
                <input
                  id="groq-key-input"
                  autoFocus
                  type={visibleKeyFields.groq ? "text" : "password"}
                  value={apiKeys.groq}
                  onChange={(e) =>
                    setApiKeys((prev) => ({ ...prev, groq: e.target.value }))
                  }
                  placeholder="gsk_..."
                  className="w-full rounded-lg border border-stone-200 bg-stone-50/70 px-3 py-2 pr-9 font-mono text-xs text-stone-900 placeholder:text-stone-400 focus:border-stone-500 focus:bg-white focus:outline-none focus:ring-2 focus:ring-stone-900/10"
                />
                <button
                  type="button"
                  onClick={() =>
                    setVisibleKeyFields((prev) => ({
                      ...prev,
                      groq: !prev.groq,
                    }))
                  }
                  aria-label={
                    visibleKeyFields.groq
                      ? "Ẩn Groq API Key"
                      : "Hiện Groq API Key"
                  }
                  className="absolute inset-y-0 right-0 flex items-center pr-2.5 text-stone-400 hover:text-stone-700"
                >
                  {visibleKeyFields.groq ? (
                    <EyeOff className="h-4 w-4" />
                  ) : (
                    <Eye className="h-4 w-4" />
                  )}
                </button>
              </div>
            </div>

            {/* Gemini API Key */}
            <div className="space-y-1.5">
              <div className="flex items-center justify-between text-xs">
                <label
                  htmlFor="gemini-key-input"
                  className="font-medium text-stone-800"
                >
                  Google Gemini API Key{" "}
                  <span className="font-normal text-stone-500">
                    (Tổng hợp song ngữ)
                  </span>
                </label>
                <span
                  className={`rounded px-1.5 py-0.5 text-[10px] font-medium ${
                    hasGeminiKey
                      ? "bg-emerald-50 text-emerald-700"
                      : "bg-stone-100 text-stone-500"
                  }`}
                >
                  {hasGeminiKey ? "Đã lưu" : "Chưa có"}
                </span>
              </div>
              <div className="relative">
                <input
                  id="gemini-key-input"
                  type={visibleKeyFields.gemini ? "text" : "password"}
                  value={apiKeys.gemini}
                  onChange={(e) =>
                    setApiKeys((prev) => ({ ...prev, gemini: e.target.value }))
                  }
                  placeholder="AIzaSy..."
                  className="w-full rounded-lg border border-stone-200 bg-stone-50/70 px-3 py-2 pr-9 font-mono text-xs text-stone-900 placeholder:text-stone-400 focus:border-stone-500 focus:bg-white focus:outline-none focus:ring-2 focus:ring-stone-900/10"
                />
                <button
                  type="button"
                  onClick={() =>
                    setVisibleKeyFields((prev) => ({
                      ...prev,
                      gemini: !prev.gemini,
                    }))
                  }
                  aria-label={
                    visibleKeyFields.gemini
                      ? "Ẩn Gemini API Key"
                      : "Hiện Gemini API Key"
                  }
                  className="absolute inset-y-0 right-0 flex items-center pr-2.5 text-stone-400 hover:text-stone-700"
                >
                  {visibleKeyFields.gemini ? (
                    <EyeOff className="h-4 w-4" />
                  ) : (
                    <Eye className="h-4 w-4" />
                  )}
                </button>
              </div>
            </div>
          </div>

          <div className="mt-6 flex items-center justify-end gap-2 border-t border-stone-100 pt-4">
            <button
              type="button"
              onClick={() => setShowKeyModal(false)}
              className="rounded-lg border border-stone-200 px-3.5 py-2 text-xs font-medium text-stone-600 transition hover:bg-stone-50"
            >
              Đóng
            </button>
            <button
              type="button"
              onClick={handleSaveApiKeysModal}
              className="inline-flex items-center gap-1.5 rounded-lg bg-stone-900 px-4 py-2 text-xs font-medium text-stone-50 transition hover:bg-stone-800"
            >
              <Check className="h-3.5 w-3.5" />
              <span>Lưu API Keys</span>
            </button>
          </div>
        </div>
      </dialog>

      {/* MAIN STUDIO WORKSPACE */}
      <main className="mx-auto w-full max-w-6xl flex-1 px-4 py-7 sm:px-6 space-y-8">
        {errorMessage && (
          <div className="flex items-start gap-3 rounded-xl border border-rose-200 bg-rose-50/90 px-4 py-3 text-sm text-rose-900">
            <AlertCircle className="mt-0.5 h-4.5 w-4.5 shrink-0 text-rose-600" />
            <p className="flex-1 text-xs leading-relaxed text-rose-800">
              {errorMessage}
            </p>
            <button
              type="button"
              onClick={() => setErrorMessage(null)}
              className="rounded px-2 py-0.5 text-xs font-medium text-rose-700 hover:bg-rose-100"
            >
              Đóng
            </button>
          </div>
        )}

        {successMessage && (
          <div className="flex items-start gap-3 rounded-xl border border-emerald-200 bg-emerald-50/80 px-4 py-3 text-sm text-emerald-950">
            <CheckCircle2 className="mt-0.5 h-4.5 w-4.5 shrink-0 text-emerald-700" />
            <p className="flex-1 text-xs leading-relaxed text-emerald-900">
              {successMessage}
            </p>
            <button
              type="button"
              onClick={() => setSuccessMessage(null)}
              className="rounded px-2 py-0.5 text-xs font-medium text-emerald-800 hover:bg-emerald-100"
            >
              Đóng
            </button>
          </div>
        )}

        {/* SECTION 1: 4 INPUT ZONES */}
        <section className="space-y-5">
          <div className="flex flex-col gap-2 sm:flex-row sm:items-end sm:justify-between">
            <div>
              <h2 className="text-lg font-semibold tracking-tight text-stone-900">
                1. Dữ liệu đầu vào
              </h2>
              <p className="mt-0.5 text-xs text-stone-500">
                Chọn file ghi âm (tối đa 2 tiếng) và file mẫu Word (.docx) của công ty.
              </p>
            </div>

            <button
              type="button"
              onClick={handleLoadSampleResult}
              className="inline-flex w-fit items-center gap-1.5 rounded-lg border border-stone-200 bg-white px-3 py-1.5 text-xs font-medium text-stone-700 transition hover:border-stone-300 hover:bg-stone-50"
            >
              <Wand2 className="h-3.5 w-3.5 text-stone-500" />
              <span>Xem bản mẫu (Demo)</span>
            </button>
          </div>

          <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
            {/* ZONE 1: Audio File */}
            <div className="flex flex-col rounded-2xl border border-stone-200/90 bg-white p-5">
              <div className="mb-3 flex items-start justify-between gap-2">
                <div className="flex items-center gap-2.5">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-stone-100 text-stone-700">
                    <FileAudio className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-stone-900">
                      Vùng 1: File ghi âm
                    </h3>
                    <p className="text-xs text-stone-500">
                      .mp3, .m4a, .wav, .ogg, .mp4 · Tự cắt &amp; nén Mono 16kHz
                    </p>
                  </div>
                </div>
                <span className="shrink-0 rounded-md bg-stone-100 px-2 py-0.5 font-mono text-[11px] font-medium text-stone-600">
                  Tối đa 2h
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
                  className={`flex flex-1 cursor-pointer flex-col items-center justify-center rounded-xl border border-dashed p-6 text-center transition ${
                    isDraggingAudio
                      ? "border-stone-900 bg-stone-100/70"
                      : "border-stone-300 bg-[#FAF9F6] hover:border-stone-400 hover:bg-stone-100/50"
                  }`}
                >
                  <UploadCloud className="mb-2 h-5 w-5 text-stone-500" />
                  <p className="text-sm font-medium text-stone-800">
                    Kéo thả file ghi âm hoặc{" "}
                    <span className="underline underline-offset-2">chọn từ máy</span>
                  </p>
                  <p className="mt-1 text-xs text-stone-500">
                    Tự động chia đoạn 12–15 phút (dưới 20MB/đoạn) trên trình duyệt
                  </p>
                </div>
              ) : (
                <div className="flex flex-1 flex-col justify-between rounded-xl border border-stone-200 bg-[#FAF9F6] p-4">
                  <div className="flex items-start justify-between gap-3">
                    <div className="flex items-start gap-3 min-w-0">
                      <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-stone-900 text-stone-50">
                        <FileAudio className="h-4.5 w-4.5" />
                      </div>
                      <div className="min-w-0">
                        <p className="truncate text-sm font-medium text-stone-900">
                          {audioFile.name}
                        </p>
                        <div className="mt-1 flex flex-wrap items-center gap-2 text-xs text-stone-500">
                          <span className="font-mono text-[11px] text-stone-700">
                            {formatFileSize(audioFile.size)}
                          </span>
                          <span>·</span>
                          <span className="text-emerald-700">Sẵn sàng xử lý</span>
                        </div>
                      </div>
                    </div>

                    <button
                      type="button"
                      onClick={() => {
                        setAudioFile(null);
                        if (audioPreviewUrl)
                          URL.revokeObjectURL(audioPreviewUrl);
                        setAudioPreviewUrl(null);
                        if (audioInputRef.current)
                          audioInputRef.current.value = "";
                      }}
                      title="Xóa file ghi âm"
                      aria-label="Xóa file ghi âm"
                      className="rounded-lg p-1.5 text-stone-400 transition hover:bg-rose-50 hover:text-rose-600"
                    >
                      <Trash2 className="h-4 w-4" />
                    </button>
                  </div>

                  {audioPreviewUrl && (
                    <div className="mt-3 pt-3 border-t border-stone-200/80">
                      <audio
                        controls
                        src={audioPreviewUrl}
                        className="h-8 w-full"
                      />
                    </div>
                  )}
                </div>
              )}
            </div>

            {/* ZONE 2: Word Template (.docx) */}
            <div className="flex flex-col rounded-2xl border border-stone-200/90 bg-white p-5">
              <div className="mb-3 flex items-start justify-between gap-2">
                <div className="flex items-center gap-2.5">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-stone-100 text-stone-700">
                    <FileText className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-stone-900">
                      Vùng 2: File mẫu Word (.docx)
                    </h3>
                    <p className="text-xs text-stone-500">
                      Dùng mẫu có sẵn hoặc tải lên biên bản thực tế (có/không có {"{{...}}"})
                    </p>
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() => handleUseBuiltInDocx(true)}
                  className="inline-flex shrink-0 items-center gap-1 text-xs font-medium text-stone-600 hover:text-stone-900 hover:underline"
                >
                  <FileDown className="h-3.5 w-3.5" />
                  <span>Tải mẫu</span>
                </button>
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
                  className={`flex flex-1 cursor-pointer flex-col items-center justify-center rounded-xl border border-dashed p-6 text-center transition ${
                    isDraggingDocx
                      ? "border-stone-900 bg-stone-100/70"
                      : "border-stone-300 bg-[#FAF9F6] hover:border-stone-400 hover:bg-stone-100/50"
                  }`}
                >
                  <FileText className="mb-2 h-5 w-5 text-stone-500" />
                  <p className="text-sm font-medium text-stone-800">
                    Kéo thả file <span className="font-mono text-xs">.docx</span>{" "}
                    hoặc{" "}
                    <span className="underline underline-offset-2">chọn file</span>
                  </p>
                  <p className="mt-1 text-xs text-stone-500">
                    Tự thích ứng số cột bảng biểu và giữ nguyên logo, font gốc
                  </p>
                </div>
              ) : (
                <div className="flex flex-1 flex-col justify-between rounded-xl border border-stone-200 bg-[#FAF9F6] p-4">
                  <div className="flex items-start justify-between gap-2">
                    <div className="flex items-start gap-3 min-w-0">
                      <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-stone-800 text-stone-50">
                        <FileText className="h-4.5 w-4.5" />
                      </div>
                      <div className="min-w-0">
                        <p className="truncate text-sm font-medium text-stone-900">
                          {docxFile.name}
                        </p>
                        <div className="mt-1 flex flex-wrap items-center gap-1.5 text-xs text-stone-500">
                          <span className="font-mono text-[11px] text-stone-700">
                            {formatFileSize(docxFile.size)}
                          </span>
                          <span>·</span>
                          <span className="text-emerald-700">
                            {docxStructure.mode === "adaptive"
                              ? "Tự thích ứng cấu trúc"
                              : `${docxStructure.variables.length} thẻ biến`}
                          </span>
                        </div>
                      </div>
                    </div>

                    <div className="flex items-center gap-1 shrink-0">
                      <button
                        type="button"
                        onClick={() => docxInputRef.current?.click()}
                        className="rounded-md px-2 py-1 text-xs font-medium text-stone-700 hover:bg-stone-200/70"
                      >
                        Đổi file
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setDocxFile(null);
                          setDocxBuffer(null);
                          setDocxStructure(null);
                          if (docxInputRef.current)
                            docxInputRef.current.value = "";
                        }}
                        title="Xóa file mẫu"
                        aria-label="Xóa file mẫu"
                        className="rounded-lg p-1.5 text-stone-400 transition hover:bg-rose-50 hover:text-rose-600"
                      >
                        <Trash2 className="h-4 w-4" />
                      </button>
                    </div>
                  </div>

                  <div className="mt-3 flex flex-wrap gap-1.5 border-t border-stone-200/80 pt-3">
                    {docxStructure.hasAttendeesTable && (
                      <span className="inline-flex items-center gap-1 rounded-md bg-white px-2 py-0.5 text-[11px] font-medium text-stone-700 ring-1 ring-inset ring-stone-200">
                        <Table2 className="h-3 w-3 text-stone-500" />
                        Bảng tham dự ({docxStructure.attendeesColumns.length} cột)
                      </span>
                    )}
                    {docxStructure.hasActionItemsTable && (
                      <span className="inline-flex items-center gap-1 rounded-md bg-white px-2 py-0.5 text-[11px] font-medium text-stone-700 ring-1 ring-inset ring-stone-200">
                        <ListChecks className="h-3 w-3 text-stone-500" />
                        Bảng công việc ({docxStructure.actionItemsColumns.length} cột)
                      </span>
                    )}
                    {docxStructure.mode === "template" ? (
                      docxStructure.variables.slice(0, 6).map((v) => (
                        <span
                          key={v}
                          className="rounded-md bg-white px-2 py-0.5 font-mono text-[11px] text-stone-700 ring-1 ring-inset ring-stone-200"
                        >
                          {`{{${v}}}`}
                        </span>
                      ))
                    ) : (
                      <span className="rounded-md bg-white px-2 py-0.5 text-[11px] text-stone-600 ring-1 ring-inset ring-stone-200">
                        {docxStructure.sections.length} mục nội dung
                      </span>
                    )}
                  </div>
                </div>
              )}
            </div>

            {/* ZONE 3: Personnel Context & Notes */}
            <div className="flex flex-col rounded-2xl border border-stone-200/90 bg-white p-5">
              <div className="mb-3 flex items-start justify-between gap-2">
                <div className="flex items-center gap-2.5">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-stone-100 text-stone-700">
                    <Users className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-stone-900">
                      Vùng 3: Ngữ cảnh nhân sự &amp; thuật ngữ
                    </h3>
                    <p className="text-xs text-stone-500">
                      Tên người họp, chức vụ Việt/Trung, mã đơn hàng để nhận diện chính xác
                    </p>
                  </div>
                </div>
                <span className="shrink-0 rounded-md bg-stone-100 px-2 py-0.5 text-[11px] text-stone-500">
                  Tùy chọn
                </span>
              </div>

              <textarea
                rows={4}
                value={contextNotes}
                onChange={(e) => setContextNotes(e.target.value)}
                placeholder="VD: Ngày họp 14/11/2026 tại Nhà máy A. Chủ tọa: Ông Trương Vĩ (张伟 - Giám đốc), Thư ký: Chị Hoa, Xưởng Nhuộm: Anh Dũng, QC: Chị Lan..."
                className="w-full flex-1 resize-none rounded-xl border border-stone-200 bg-[#FAF9F6] p-3 text-sm leading-relaxed text-stone-800 placeholder:text-stone-400 transition focus:border-stone-500 focus:bg-white focus:outline-none focus:ring-2 focus:ring-stone-900/10"
              />
            </div>

            {/* ZONE 4: Language & Detail Level */}
            <div className="flex flex-col justify-between gap-4 rounded-2xl border border-stone-200/90 bg-white p-5">
              <div>
                <div className="mb-2.5 flex items-center gap-2.5">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-stone-100 text-stone-700">
                    <Languages className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-stone-900">
                      Vùng 4: Ngôn ngữ xuất biên bản
                    </h3>
                    <p className="text-xs text-stone-500">
                      Trình bày song ngữ theo cặp dòng Việt / Trung chuẩn văn phòng &amp; nhà máy
                    </p>
                  </div>
                </div>

                <div
                  role="radiogroup"
                  aria-label="Ngôn ngữ xuất biên bản"
                  className="grid grid-cols-3 gap-1 rounded-xl bg-stone-100/90 p-1"
                >
                  {(
                    [
                      { id: "vi", label: "Tiếng Việt" },
                      { id: "vi-zh", label: "Song ngữ Việt - Trung" },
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
                        className={`rounded-lg px-2 py-2 text-xs font-medium transition ${
                          active
                            ? "bg-stone-900 text-stone-50 shadow-sm"
                            : "text-stone-600 hover:text-stone-900"
                        }`}
                      >
                        {lang.label}
                      </button>
                    );
                  })}
                </div>
              </div>

              <div className="border-t border-stone-100 pt-3">
                <div className="mb-2 flex items-center gap-2">
                  <SlidersHorizontal className="h-3.5 w-3.5 text-stone-500" />
                  <h3 className="text-xs font-semibold text-stone-700">
                    Mức độ chi tiết
                  </h3>
                </div>

                <div
                  role="radiogroup"
                  aria-label="Mức độ chi tiết của biên bản"
                  className="grid grid-cols-3 gap-1 rounded-xl bg-stone-100/90 p-1"
                >
                  {(
                    [
                      { id: "concise", label: "Ngắn gọn" },
                      { id: "standard", label: "Tiêu chuẩn" },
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
                        className={`rounded-lg px-2 py-1.5 text-xs font-medium transition ${
                          active
                            ? "bg-white text-stone-900 shadow-sm ring-1 ring-stone-200/80"
                            : "text-stone-600 hover:text-stone-900"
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

          {/* PRIMARY ACTION BAR */}
          <div className="flex flex-col items-start justify-between gap-4 rounded-2xl border border-stone-200/90 bg-white px-5 py-4 sm:flex-row sm:items-center">
            <div className="space-y-0.5 text-xs text-stone-600">
              <p className="font-medium text-stone-900">
                {activeModeMeta.fullLabel}
              </p>
              <p>
                Model tổng hợp:{" "}
                <span className="font-mono text-stone-800">{activeModelId}</span>{" "}
                · Chuẩn NDJSON · Lưu tạm bản gỡ băng trên trình duyệt
              </p>
            </div>

            <button
              type="button"
              onClick={handleAnalyze}
              disabled={isAnalyzing}
              className="inline-flex w-full sm:w-auto shrink-0 items-center justify-center gap-2 rounded-xl bg-stone-900 px-6 py-3 text-sm font-medium text-stone-50 shadow-sm transition hover:bg-stone-800 focus:outline-none focus:ring-2 focus:ring-stone-900 focus:ring-offset-2 disabled:cursor-not-allowed disabled:opacity-60"
            >
              {isAnalyzing ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  <span>Đang xử lý...</span>
                </>
              ) : (
                <>
                  <Sparkles className="h-4 w-4" />
                  <span>Tạo biên bản</span>
                </>
              )}
            </button>
          </div>

          {/* 3-STAGE PROGRESS PANEL */}
          {isAnalyzing && (
            <div className="rounded-2xl border border-stone-200 bg-white p-5 space-y-4">
              <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
                {[
                  {
                    stage: 1,
                    title: "1. Gỡ băng âm thanh",
                    sub:
                      processingMode === "gemini-only"
                        ? "Tải lên Gemini Files API"
                        : "Mono 16kHz · Groq Whisper",
                  },
                  {
                    stage: 2,
                    title: "2. Tổng hợp song ngữ",
                    sub: `NDJSON · ${activeModelId}`,
                  },
                  {
                    stage: 3,
                    title: "3. Đổ vào mẫu Word",
                    sub: "Thích ứng bảng & cấu trúc .docx",
                  },
                ].map((s) => {
                  const isDone = currentStage > s.stage;
                  const isCurrent = currentStage === s.stage;
                  return (
                    <div
                      key={s.stage}
                      className={`flex items-center gap-3 rounded-xl border p-3 transition ${
                        isCurrent
                          ? "border-stone-900/30 bg-[#FAF9F6]"
                          : isDone
                          ? "border-emerald-200 bg-emerald-50/40"
                          : "border-stone-100 bg-stone-50/50 opacity-55"
                      }`}
                    >
                      <div
                        className={`flex h-7 w-7 shrink-0 items-center justify-center rounded-full text-xs font-semibold ${
                          isCurrent
                            ? "bg-stone-900 text-stone-50"
                            : isDone
                            ? "bg-emerald-700 text-white"
                            : "bg-stone-200 text-stone-600"
                        }`}
                      >
                        {isDone ? (
                          <Check className="h-3.5 w-3.5" />
                        ) : isCurrent ? (
                          <Loader2 className="h-3.5 w-3.5 animate-spin" />
                        ) : (
                          s.stage
                        )}
                      </div>
                      <div className="min-w-0">
                        <p className="truncate text-xs font-semibold text-stone-900">
                          {s.title}
                        </p>
                        <p className="truncate text-[11px] text-stone-500">
                          {s.sub}
                        </p>
                      </div>
                    </div>
                  );
                })}
              </div>

              <div className="space-y-1.5">
                <div className="h-1.5 w-full overflow-hidden rounded-full bg-stone-100">
                  <div
                    className="h-full rounded-full bg-stone-900 transition-all duration-300"
                    style={{
                      width:
                        currentStage === 1
                          ? `${Math.max(6, Math.round(stagePercent * 0.55))}%`
                          : currentStage === 2
                          ? `${Math.min(92, 55 + Math.round(stagePercent * 0.37))}%`
                          : "98%",
                    }}
                  />
                </div>
                <p className="text-xs font-medium text-stone-700">
                  {analysisStepText}
                </p>
              </div>
            </div>
          )}
        </section>

        {/* SECTION 2: REVIEW, EDIT & EXPORT DOCX */}
        {hasResult && (
          <section
            ref={resultsSectionRef}
            className="space-y-6 border-t border-stone-200 pt-8"
          >
            <div className="flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between">
              <div>
                <div className="flex items-center gap-2">
                  <h2 className="text-lg font-semibold tracking-tight text-stone-900">
                    2. Chỉnh sửa &amp; xuất file Word
                  </h2>
                  {isDemoResult && (
                    <span className="rounded-md bg-stone-200/80 px-2 py-0.5 text-[11px] font-medium text-stone-700">
                      Bản mẫu Demo
                    </span>
                  )}
                </div>
                <p className="mt-0.5 text-xs text-stone-500">
                  Đổi tên người nói hàng loạt, cập nhật bảng biểu và tải xuống file{" "}
                  <code className="font-mono text-stone-700">.docx</code>.
                </p>
              </div>

              <button
                type="button"
                onClick={handleDownloadDocx}
                className="inline-flex items-center justify-center gap-2 rounded-xl bg-emerald-700 px-5 py-2.5 text-sm font-medium text-white shadow-sm transition hover:bg-emerald-800"
              >
                <Download className="h-4 w-4" />
                <span>Tải file .docx</span>
              </button>
            </div>

            {/* PART 1: SPEAKER RENAME TABLE */}
            <div className="rounded-2xl border border-stone-200/90 bg-white p-5">
              <div className="mb-4 flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
                <div className="flex items-center gap-2.5">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-stone-100 text-stone-700">
                    <UserCheck className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-stone-900">
                      Đổi tên người nói hàng loạt
                    </h3>
                    <p className="text-xs text-stone-500">
                      Sửa một tên tại đây sẽ tự thay thế trên toàn bộ biên bản và bảng biểu.
                    </p>
                  </div>
                </div>

                {lastReplaceNotice && (
                  <span className="inline-flex items-center gap-1.5 rounded-lg bg-stone-100 px-3 py-1 text-xs font-medium text-stone-700">
                    <Sparkles className="h-3.5 w-3.5 text-stone-500" />
                    {lastReplaceNotice}
                  </span>
                )}
              </div>

              {speakers.length > 0 ? (
                <div className="overflow-x-auto rounded-xl border border-stone-200">
                  <table className="min-w-full divide-y divide-stone-200 text-left text-sm">
                    <thead className="bg-[#FAF9F6] text-xs font-medium text-stone-600">
                      <tr>
                        <th className="px-4 py-2.5 w-24">Mã</th>
                        <th className="px-4 py-2.5 w-72">Tên hiển thị</th>
                        <th className="px-4 py-2.5">Ghi chú nhận diện</th>
                        <th className="px-4 py-2.5 w-28 text-center">Xuất hiện</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-stone-100 bg-white">
                      {speakers.map((speaker) => {
                        const occurrences = countOccurrencesAll(
                          speaker.appliedLabel
                        );
                        return (
                          <tr
                            key={speaker.id}
                            className="hover:bg-stone-50/70 transition"
                          >
                            <td className="px-4 py-2.5 align-middle">
                              <span className="rounded bg-stone-100 px-2 py-0.5 font-mono text-xs text-stone-700">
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
                                    handleSpeakerNameChange(
                                      speaker.id,
                                      e.target.value
                                    )
                                  }
                                  onBlur={() => handleSpeakerBlur(speaker.id)}
                                  placeholder="Nhập tên người nói..."
                                  className="w-full rounded-lg border border-stone-200 bg-white px-3 py-1.5 pr-8 text-sm font-medium text-stone-900 transition focus:border-stone-500 focus:outline-none focus:ring-2 focus:ring-stone-900/10"
                                />
                                <Edit3 className="pointer-events-none absolute right-2.5 top-2.5 h-3.5 w-3.5 text-stone-400" />
                              </div>
                            </td>
                            <td className="px-4 py-2.5 align-middle text-xs leading-relaxed text-stone-600">
                              {speaker.evidence}
                            </td>
                            <td className="px-4 py-2.5 align-middle text-center">
                              <span className="inline-flex rounded-full bg-stone-100 px-2.5 py-0.5 text-xs font-medium text-stone-700">
                                {occurrences} lần
                              </span>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              ) : (
                <p className="text-xs text-stone-500">
                  Không có danh sách người nói.
                </p>
              )}
            </div>

            {/* PART 2: ATTENDEES TABLE */}
            <div className="rounded-2xl border border-stone-200/90 bg-white p-5">
              <div className="mb-4 flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
                <div className="flex items-center gap-2.5">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-stone-100 text-stone-700">
                    <Table2 className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-stone-900">
                      Thành phần tham dự / 参会人员 ({attendees.length})
                    </h3>
                    <p className="text-xs text-stone-500">
                      Tự động thêm hoặc bớt dòng cho khớp bảng trong file Word gốc.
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
                  className="inline-flex items-center gap-1.5 rounded-lg border border-stone-200 bg-white px-3 py-1.5 text-xs font-medium text-stone-700 transition hover:bg-stone-50"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>Thêm người</span>
                </button>
              </div>

              <div className="overflow-x-auto rounded-xl border border-stone-200">
                <table className="min-w-full divide-y divide-stone-200 text-left text-sm">
                  <thead className="bg-[#FAF9F6] text-xs font-medium text-stone-600">
                    <tr>
                      <th className="px-3 py-2.5 w-14 text-center">STT</th>
                      <th className="px-3 py-2.5 w-64">Họ và tên / 姓名</th>
                      <th className="px-3 py-2.5">
                        Chức vụ &amp; Bộ phận / 职位与部门
                      </th>
                      <th className="px-3 py-2.5 w-44">Ghi chú / 备注</th>
                      <th className="px-3 py-2.5 w-12 text-center">Xóa</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-stone-100 bg-white">
                    {attendees.map((row, idx) => (
                      <tr key={idx} className="hover:bg-stone-50/60">
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={row.stt}
                            onChange={(e) => {
                              const val = e.target.value;
                              setAttendees((prev) =>
                                prev.map((r, i) =>
                                  i === idx ? { ...r, stt: val } : r
                                )
                              );
                            }}
                            className="w-full rounded border border-stone-200 px-2 py-1 text-center text-xs focus:border-stone-500 focus:outline-none"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={row.name}
                            onChange={(e) => {
                              const val = e.target.value;
                              setAttendees((prev) =>
                                prev.map((r, i) =>
                                  i === idx ? { ...r, name: val } : r
                                )
                              );
                            }}
                            placeholder="Tên Việt / 中文姓名"
                            className="w-full rounded border border-stone-200 px-2.5 py-1 text-xs font-medium focus:border-stone-500 focus:outline-none"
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
                            className="w-full rounded border border-stone-200 px-2.5 py-1 text-xs focus:border-stone-500 focus:outline-none"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={row.note}
                            onChange={(e) => {
                              const val = e.target.value;
                              setAttendees((prev) =>
                                prev.map((r, i) =>
                                  i === idx ? { ...r, note: val } : r
                                )
                              );
                            }}
                            placeholder="Chủ trì / 主持..."
                            className="w-full rounded border border-stone-200 px-2.5 py-1 text-xs focus:border-stone-500 focus:outline-none"
                          />
                        </td>
                        <td className="px-3 py-2 text-center">
                          <button
                            type="button"
                            onClick={() =>
                              setAttendees((prev) =>
                                prev
                                  .filter((_, i) => i !== idx)
                                  .map((r, newIdx) => ({
                                    ...r,
                                    stt: String(newIdx + 1),
                                  }))
                              )
                            }
                            aria-label="Xóa dòng thành viên"
                            className="rounded p-1 text-stone-400 hover:bg-rose-50 hover:text-rose-600"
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

            {/* PART 3: CONTENT SECTIONS */}
            <div className="rounded-2xl border border-stone-200/90 bg-white p-5">
              <div className="mb-4 flex items-center gap-2.5">
                <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-stone-100 text-stone-700">
                  <Edit3 className="h-4 w-4" />
                </div>
                <div>
                  <h3 className="text-sm font-semibold text-stone-900">
                    Nội dung biên bản ({editableSections.length} mục)
                  </h3>
                  <p className="text-xs text-stone-500">
                    Chỉnh sửa trực tiếp trước khi xuất file Word.
                  </p>
                </div>
              </div>

              <div className="space-y-4">
                {editableSections.map((sec, index) => (
                  <div
                    key={sec.id}
                    className="rounded-xl border border-stone-200/80 bg-[#FAF9F6] p-4"
                  >
                    <div className="mb-2 flex items-center justify-between gap-2">
                      <label
                        htmlFor={`field-${sec.id}`}
                        className="flex flex-wrap items-center gap-2 text-xs font-semibold text-stone-800"
                      >
                        <span className="flex h-5 w-5 items-center justify-center rounded bg-stone-200/80 text-[11px] font-semibold text-stone-700">
                          {index + 1}
                        </span>
                        <span>{sec.label}</span>
                        <span className="rounded bg-white px-1.5 py-0.5 font-mono text-[10px] font-normal text-stone-500 ring-1 ring-inset ring-stone-200">
                          {sec.id}
                        </span>
                      </label>
                      <span className="shrink-0 font-mono text-[11px] text-stone-400">
                        {(fields[sec.id] || "").length} ký tự
                      </span>
                    </div>

                    <AutoResizeTextarea
                      id={`field-${sec.id}`}
                      value={fields[sec.id] || ""}
                      onChange={(newVal) => handleFieldChange(sec.id, newVal)}
                      placeholder={
                        sec.placeholder || `Nhập nội dung cho ${sec.label}...`
                      }
                    />
                  </div>
                ))}
              </div>
            </div>

            {/* PART 4: ACTION ITEMS TABLE */}
            <div className="rounded-2xl border border-stone-200/90 bg-white p-5">
              <div className="mb-4 flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
                <div className="flex items-center gap-2.5">
                  <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-stone-100 text-stone-700">
                    <ListChecks className="h-4 w-4" />
                  </div>
                  <div>
                    <h3 className="text-sm font-semibold text-stone-900">
                      Công việc cần thực hiện / 待办事项 ({actionItems.length})
                    </h3>
                    <p className="text-xs text-stone-500">
                      Tự động co giãn số dòng và khớp số cột trong file Word mẫu.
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
                  className="inline-flex items-center gap-1.5 rounded-lg border border-stone-200 bg-white px-3 py-1.5 text-xs font-medium text-stone-700 transition hover:bg-stone-50"
                >
                  <Plus className="h-3.5 w-3.5" />
                  <span>Thêm đầu việc</span>
                </button>
              </div>

              <div className="overflow-x-auto rounded-xl border border-stone-200">
                <table className="min-w-full divide-y divide-stone-200 text-left text-sm">
                  <thead className="bg-[#FAF9F6] text-xs font-medium text-stone-600">
                    <tr>
                      <th className="px-3 py-2.5 w-14 text-center">STT</th>
                      <th className="px-3 py-2.5 w-52">
                        Bộ phận phụ trách / 负责部门
                      </th>
                      <th className="px-3 py-2.5">
                        Nội dung công việc / 工作内容
                      </th>
                      <th className="px-3 py-2.5 w-36">Thời hạn / 期限</th>
                      <th className="px-3 py-2.5 w-40">Ghi chú / 备注</th>
                      <th className="px-3 py-2.5 w-12 text-center">Xóa</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-stone-100 bg-white">
                    {actionItems.map((item, idx) => (
                      <tr key={idx} className="hover:bg-stone-50/60 align-top">
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={item.stt}
                            onChange={(e) => {
                              const val = e.target.value;
                              setActionItems((prev) =>
                                prev.map((r, i) =>
                                  i === idx ? { ...r, stt: val } : r
                                )
                              );
                            }}
                            className="w-full rounded border border-stone-200 px-2 py-1 text-center text-xs focus:border-stone-500 focus:outline-none"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <textarea
                            rows={3}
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
                            className="w-full min-h-[4.5rem] rounded border border-stone-200 px-2.5 py-1.5 text-xs font-medium leading-relaxed focus:border-stone-500 focus:outline-none"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <textarea
                            rows={3}
                            value={item.taskContent}
                            onChange={(e) => {
                              const val = e.target.value;
                              setActionItems((prev) =>
                                prev.map((r, i) =>
                                  i === idx ? { ...r, taskContent: val } : r
                                )
                              );
                            }}
                            placeholder="Dòng 1: Tiếng Việt&#10;Dòng 2: 中文"
                            className="w-full min-h-[4.5rem] rounded border border-stone-200 px-2.5 py-1.5 text-xs leading-relaxed focus:border-stone-500 focus:outline-none"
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
                            className="w-full rounded border border-stone-200 px-2.5 py-1 text-xs focus:border-stone-500 focus:outline-none"
                          />
                        </td>
                        <td className="px-3 py-2">
                          <input
                            type="text"
                            value={item.note}
                            onChange={(e) => {
                              const val = e.target.value;
                              setActionItems((prev) =>
                                prev.map((r, i) =>
                                  i === idx ? { ...r, note: val } : r
                                )
                              );
                            }}
                            placeholder="Ghi chú / 备注"
                            className="w-full rounded border border-stone-200 px-2.5 py-1 text-xs focus:border-stone-500 focus:outline-none"
                          />
                        </td>
                        <td className="px-3 py-2 text-center">
                          <button
                            type="button"
                            onClick={() =>
                              setActionItems((prev) =>
                                prev
                                  .filter((_, i) => i !== idx)
                                  .map((r, newIdx) => ({
                                    ...r,
                                    stt: String(newIdx + 1),
                                  }))
                              )
                            }
                            aria-label="Xóa đầu việc"
                            className="rounded p-1 text-stone-400 hover:bg-rose-50 hover:text-rose-600"
                          >
                            <Trash2 className="h-4 w-4" />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              {/* Bottom Export Callout */}
              <div className="mt-5 flex flex-col items-start justify-between gap-3 rounded-xl border border-stone-200 bg-[#FAF9F6] px-4 py-3.5 sm:flex-row sm:items-center">
                <p className="text-xs text-stone-600">
                  Xuất giữ nguyên header, logo và khung bảng từ{" "}
                  <strong className="font-medium text-stone-900">
                    {docxFile?.name}
                  </strong>
                  .
                </p>

                <button
                  type="button"
                  onClick={handleDownloadDocx}
                  className="inline-flex w-full sm:w-auto shrink-0 items-center justify-center gap-2 rounded-xl bg-emerald-700 px-5 py-2.5 text-sm font-medium text-white shadow-sm transition hover:bg-emerald-800"
                >
                  <Download className="h-4 w-4" />
                  <span>Tải file .docx</span>
                </button>
              </div>
            </div>
          </section>
        )}
      </main>

      <footer className="mt-10 border-t border-stone-200/80 py-5">
        <div className="mx-auto flex max-w-6xl flex-col items-center justify-between gap-2 px-4 text-xs text-stone-500 sm:flex-row sm:px-6">
          <p>SmartMinutes AI · Chạy hoàn toàn trên trình duyệt (Static Export)</p>
          <p>Groq Whisper + Gemini / Groq NDJSON · Hỗ trợ ghi âm tới 2 tiếng</p>
        </div>
      </footer>
    </div>
  );
}
