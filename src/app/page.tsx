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
  CheckCircle2,
  AlertCircle,
  Download,
  Trash2,
  Loader2,
  Settings,
  Plus,
  X,
  Check,
  AlertTriangle,
  FileDown,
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
type EditorTab = "content" | "attendees" | "actions";

const PROCESSING_MODES: {
  id: ProcessingMode;
  shortLabel: string;
  fullLabel: string;
}[] = [
  {
    id: "hybrid",
    shortLabel: "Hybrid Siêu tốc",
    fullLabel: "Hybrid Siêu tốc: Groq Whisper nghe băng + Gemini tổng hợp",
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
    el.style.height = `${Math.max(88, el.scrollHeight + 4)}px`;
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
      className="auto-grow-textarea resize-none rounded-lg border border-transparent bg-[#F6F8F0] px-3.5 py-2.5 text-[14px] leading-relaxed text-[#262C12] placeholder:text-[#808A64] transition hover:border-[#DCE2CB] focus:border-[#7E961A] focus:bg-white focus:outline-none"
    />
  );
}

export default function HomePage() {
  // Mode, Models & API Keys
  const [processingMode, setProcessingMode] =
    useState<ProcessingMode>("hybrid");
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

  // Inputs
  const [audioFile, setAudioFile] = useState<File | null>(null);
  const [audioPreviewUrl, setAudioPreviewUrl] = useState<string | null>(null);
  const [isDraggingAudio, setIsDraggingAudio] = useState<boolean>(false);
  const audioInputRef = useRef<HTMLInputElement | null>(null);

  const [docxFile, setDocxFile] = useState<File | null>(null);
  const [docxBuffer, setDocxBuffer] = useState<ArrayBuffer | null>(null);
  const [docxStructure, setDocxStructure] =
    useState<DocxStructureAnalysis | null>(null);
  const [isDraggingDocx, setIsDraggingDocx] = useState<boolean>(false);
  const docxInputRef = useRef<HTMLInputElement | null>(null);

  const [contextNotes, setContextNotes] = useState<string>("");
  const [detailLevel, setDetailLevel] = useState<DetailLevel>("standard");
  const [outputLanguage, setOutputLanguage] = useState<OutputLanguage>("vi-zh");

  // Progress State
  const [isAnalyzing, setIsAnalyzing] = useState<boolean>(false);
  const [currentStage, setCurrentStage] = useState<1 | 2 | 3>(1);
  const [stagePercent, setStagePercent] = useState<number>(0);
  const [analysisStepText, setAnalysisStepText] = useState<string>("");
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [successMessage, setSuccessMessage] = useState<string | null>(null);

  // Results & Document Editor State
  const [hasResult, setHasResult] = useState<boolean>(false);
  const [isDemoResult, setIsDemoResult] = useState<boolean>(false);
  const [activeEditorTab, setActiveEditorTab] = useState<EditorTab>("content");
  const [speakers, setSpeakers] = useState<SpeakerItem[]>([]);
  const [attendees, setAttendees] = useState<AttendeeRow[]>([]);
  const [actionItems, setActionItems] = useState<ActionItemRow[]>([]);
  const [fields, setFields] = useState<Record<string, string>>({});
  const [lastReplaceNotice, setLastReplaceNotice] = useState<string | null>(
    null
  );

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

  // Sync native <dialog>
  useEffect(() => {
    const dialog = settingsDialogRef.current;
    if (!dialog) return;
    if (showKeyModal && !dialog.open) {
      dialog.showModal();
    } else if (!showKeyModal && dialog.open) {
      dialog.close();
    }
  }, [showKeyModal]);

  // Persist settings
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
            ? "Chế độ Hybrid cần Groq API Key (gsk_...) để gỡ băng nhanh."
            : "Chế độ Hybrid cần Gemini API Key để tổng hợp biên bản."
          : processingMode === "gemini-only"
          ? "Nhập Gemini API Key trong Cài đặt trước khi tiếp tục."
          : "Nhập Groq API Key (gsk_...) trong Cài đặt trước khi tiếp tục.";
      setErrorMessage(missingMsg);
      setShowKeyModal(true);
      return;
    }

    if (!audioFile) {
      setErrorMessage("Chọn file ghi âm cuộc họp trước khi tạo biên bản.");
      return;
    }

    if (!docxFile || !docxBuffer || !docxStructure) {
      setErrorMessage("Chọn file mẫu Word (.docx) trước khi tạo biên bản.");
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
      setActiveEditorTab("content");

      const cacheNote = responseData.meta.usedCachedTranscript
        ? " · dùng lại bản gỡ băng đã lưu"
        : responseData.meta.chunkCount > 1
        ? ` · ${responseData.meta.chunkCount} đoạn`
        : "";
      const fbSummary =
        responseData.meta.fallbackNotes.length > 0
          ? ` · Dự phòng: ${responseData.meta.fallbackNotes[0]}`
          : "";

      setSuccessMessage(
        `Đã tạo biên bản bằng ${responseData.meta.synthesisEngine}${cacheNote}${fbSummary}. Kiểm tra lại trước khi tải .docx.`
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
          : "Không thể xử lý file âm thanh. Kiểm tra API Key và thử lại."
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
        evidence: "Giám đốc Nhà máy — Chủ trì, chốt tiến độ tháng 11",
      },
      {
        id: "speaker_2",
        label: "Chị Nguyễn Thị Hoa / 阮氏花",
        appliedLabel: "Chị Nguyễn Thị Hoa / 阮氏花",
        evidence: "Trợ lý Sản xuất — Thư ký, xác nhận đầu việc",
      },
      {
        id: "speaker_3",
        label: "Thành viên 1",
        appliedLabel: "Thành viên 1",
        evidence: "Trưởng xưởng Nhuộm — Báo cáo 6 máy nhuộm & lò hơi số 2",
      },
      {
        id: "speaker_4",
        label: "Chị Lê Thị Lan / 黎氏兰",
        appliedLabel: "Chị Lê Thị Lan / 黎氏兰",
        evidence: "Trưởng bộ phận QC — Báo cáo tỷ lệ đạt chuẩn màu",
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
        note: "Trước 16:00 / 16点前",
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
    setActiveEditorTab("content");
    setSuccessMessage(
      'Đang mở dữ liệu mẫu minh họa (Demo). Thử sửa "Thành viên 1" ở thanh đổi tên để thấy toàn bộ biên bản tự cập nhật.'
    );

    setTimeout(() => {
      resultsSectionRef.current?.scrollIntoView({
        behavior: "smooth",
        block: "start",
      });
    }, 120);
  };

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
          label: `Trường {{${v}}}`,
          placeholder: `Nhập nội dung cho {{${v}}}...`,
        }))
      : docxStructure?.sections || ADAPTIVE_DEFAULT_SECTIONS;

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
    <div className="min-h-screen flex flex-col bg-[#F6F8F0] text-[#171B0A]">
      {/* COMPACT STUDIO TOPBAR */}
      <header className="sticky top-0 z-30 border-b border-[#E1E7D2] bg-[#F6F8F0]/92 backdrop-blur-md">
        <div className="mx-auto max-w-6xl px-4 py-2.5 sm:px-6">
          <div className="flex flex-col gap-2.5 lg:flex-row lg:items-center lg:justify-between">
            {/* Brand: typographic wordmark, no invented mark */}
            <div className="flex items-baseline gap-2.5">
              <span className="inline-flex items-center gap-2 text-[16px] font-semibold tracking-tight text-[#171B0A]">
                <span className="h-2.5 w-2.5 rounded-[3px] bg-[#BFDB38] ring-1 ring-[#171B0A]/15" aria-hidden="true" />
                SmartMinutes AI
              </span>
              <span className="hidden sm:inline text-xs text-[#636D45]">
                Biên bản họp Việt - Trung (.docx)
              </span>
            </div>

            {/* Mode Switcher + Model + Settings */}
            <div className="flex flex-wrap items-center gap-2">
              <div
                role="radiogroup"
                aria-label="Chế độ xử lý âm thanh"
                className="inline-flex items-center rounded-lg bg-[#E7ECD9] p-0.5"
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
                      className={`rounded-md px-2.5 py-1.5 text-xs font-medium transition ${
                        active
                          ? "bg-[#BFDB38] text-[#171B0A] font-semibold shadow-sm"
                          : "text-[#4E5830] hover:text-[#171B0A]"
                      }`}
                    >
                      {m.shortLabel}
                    </button>
                  );
                })}
              </div>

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
                  className="h-8 max-w-[235px] sm:max-w-[255px] rounded-lg border border-[#DCE2CB] bg-white px-2.5 text-xs font-medium text-[#262C12] transition focus:border-[#6E8413] focus:outline-none"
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
                  className="inline-flex h-8 w-8 shrink-0 items-center justify-center rounded-lg border border-[#DCE2CB] bg-white text-[#4E5830] transition hover:border-[#C7D0AE] hover:text-[#171B0A] disabled:opacity-50"
                >
                  <RefreshCw
                    className={`h-3.5 w-3.5 ${
                      isRefreshingModels ? "animate-spin text-[#171B0A]" : ""
                    }`}
                  />
                </button>
              </div>

              <button
                type="button"
                onClick={() => setShowKeyModal(true)}
                className={`inline-flex h-8 shrink-0 items-center gap-1.5 rounded-lg border px-3 text-xs font-medium transition ${
                  isModeKeysReady
                    ? "border-[#DCE2CB] bg-white text-[#39421D] hover:border-[#C7D0AE] hover:text-[#171B0A]"
                    : "border-amber-300 bg-amber-50 text-amber-900 hover:bg-amber-100/70"
                }`}
              >
                <Settings className="h-3.5 w-3.5" />
                <span>API Keys</span>
                <span
                  className={`h-1.5 w-1.5 rounded-full ${
                    isModeKeysReady ? "bg-[#7E961A]" : "bg-amber-600"
                  }`}
                />
              </button>
            </div>
          </div>

          {modelStatusMsg && (
            <div
              className={`mt-2 flex items-center justify-between rounded-lg border px-3 py-1.5 text-xs ${
                modelStatusMsg.type === "success"
                  ? "border-[#C8DA75] bg-[#F3F8DD] text-[#232B0B]"
                  : "border-rose-200 bg-rose-50 text-rose-800"
              }`}
            >
              <span>{modelStatusMsg.text}</span>
              <button
                type="button"
                onClick={() => setModelStatusMsg(null)}
                className="ml-3 font-medium underline opacity-80 hover:opacity-100"
              >
                Đóng
              </button>
            </div>
          )}
        </div>
      </header>

      {/* NATIVE <dialog>: API KEYS SETTINGS */}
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
        className="w-full max-w-md rounded-2xl border border-[#DCE2CB] bg-white p-0 text-[#171B0A] shadow-2xl"
      >
        <div className="p-6">
          <div className="flex items-start justify-between gap-3 border-b border-[#EBF0DF] pb-4">
            <div>
              <h1
                id="api-keys-dialog-title"
                className="text-base font-semibold text-[#171B0A]"
              >
                Cài đặt API Keys
              </h1>
              <p className="mt-0.5 text-xs text-[#636D45]">
                Lưu trong trình duyệt (localStorage), gửi thẳng tới Groq và Google.
              </p>
            </div>
            <button
              type="button"
              onClick={() => setShowKeyModal(false)}
              aria-label="Đóng cài đặt"
              className="rounded-lg p-1 text-[#808A64] transition hover:bg-[#EDF1E2] hover:text-[#39421D]"
            >
              <X className="h-4 w-4" />
            </button>
          </div>

          <div className="mt-4 space-y-4">
            <div className="space-y-1.5">
              <div className="flex items-center justify-between text-xs">
                <label
                  htmlFor="groq-key-input"
                  className="font-medium text-[#262C12]"
                >
                  Groq API Key
                </label>
                <span className="text-[11px] text-[#636D45]">
                  {hasGroqKey ? "Đã lưu" : "Cần cho chế độ Hybrid & Chỉ Groq"}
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
                  className="w-full rounded-lg border border-[#DCE2CB] bg-[#F6F8F0] px-3 py-2 pr-9 font-mono text-xs text-[#171B0A] placeholder:text-[#808A64] focus:border-[#6E8413] focus:bg-white focus:outline-none"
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
                    visibleKeyFields.groq ? "Ẩn Groq Key" : "Hiện Groq Key"
                  }
                  className="absolute inset-y-0 right-0 flex items-center pr-2.5 text-[#808A64] hover:text-[#39421D]"
                >
                  {visibleKeyFields.groq ? (
                    <EyeOff className="h-4 w-4" />
                  ) : (
                    <Eye className="h-4 w-4" />
                  )}
                </button>
              </div>
            </div>

            <div className="space-y-1.5">
              <div className="flex items-center justify-between text-xs">
                <label
                  htmlFor="gemini-key-input"
                  className="font-medium text-[#262C12]"
                >
                  Google Gemini API Key
                </label>
                <span className="text-[11px] text-[#636D45]">
                  {hasGeminiKey ? "Đã lưu" : "Cần cho Hybrid & Chỉ Gemini"}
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
                  className="w-full rounded-lg border border-[#DCE2CB] bg-[#F6F8F0] px-3 py-2 pr-9 font-mono text-xs text-[#171B0A] placeholder:text-[#808A64] focus:border-[#6E8413] focus:bg-white focus:outline-none"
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
                      ? "Ẩn Gemini Key"
                      : "Hiện Gemini Key"
                  }
                  className="absolute inset-y-0 right-0 flex items-center pr-2.5 text-[#808A64] hover:text-[#39421D]"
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

          <div className="mt-6 flex items-center justify-end gap-2 border-t border-[#EBF0DF] pt-4">
            <button
              type="button"
              onClick={() => setShowKeyModal(false)}
              className="rounded-lg border border-[#DCE2CB] px-3.5 py-2 text-xs font-medium text-[#4E5830] transition hover:bg-[#F2F5E8]"
            >
              Đóng
            </button>
            <button
              type="button"
              onClick={handleSaveApiKeysModal}
              className="inline-flex items-center gap-1.5 rounded-lg bg-[#BFDB38] px-4 py-2 text-xs font-semibold text-[#171B0A] transition hover:bg-[#B0CC29]"
            >
              <Check className="h-3.5 w-3.5" />
              <span>Lưu API Keys</span>
            </button>
          </div>
        </div>
      </dialog>

      {/* MAIN STUDIO WORKSPACE */}
      <main className="mx-auto w-full max-w-6xl flex-1 px-4 py-6 sm:px-6 space-y-8">
        {/* Feedback alerts */}
        {errorMessage && (
          <div className="flex items-start gap-3 rounded-xl border border-rose-200 bg-rose-50 px-4 py-3 text-xs text-rose-900">
            <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-rose-600" />
            <p className="flex-1 leading-relaxed">{errorMessage}</p>
            <button
              type="button"
              onClick={() => setErrorMessage(null)}
              className="font-medium underline opacity-80 hover:opacity-100"
            >
              Đóng
            </button>
          </div>
        )}

        {successMessage && (
          <div className="flex items-start gap-3 rounded-xl border border-[#C8DA75] bg-[#F3F8DD] px-4 py-3 text-xs text-[#232B0B]">
            <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-[#53660E]" />
            <p className="flex-1 leading-relaxed">{successMessage}</p>
            <button
              type="button"
              onClick={() => setSuccessMessage(null)}
              className="font-medium underline opacity-80 hover:opacity-100"
            >
              Đóng
            </button>
          </div>
        )}

        {/* ABOVE-THE-FOLD ASYMMETRIC STUDIO WORKSPACE (7 cols Left / 5 cols Right) */}
        <section className="grid grid-cols-1 gap-6 lg:grid-cols-12 lg:items-start">
          {/* LEFT COLUMN (7 cols): Audio Dropzone + Word Template + Context */}
          <div className="lg:col-span-7 rounded-2xl border border-[#DCE2CB] bg-white divide-y divide-[#E1E7D2]">
            {/* Block A: Audio File */}
            <div className="p-5">
              <div className="mb-3 flex items-baseline justify-between gap-2">
                <h2 className="text-sm font-semibold text-[#171B0A]">
                  File ghi âm cuộc họp
                </h2>
                <span className="text-xs text-[#636D45]">
                  Tối đa 2 tiếng · .mp3, .m4a, .wav, .ogg, .mp4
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
                  className={`flex cursor-pointer flex-col items-center justify-center rounded-xl border border-dashed px-5 py-7 text-center transition ${
                    isDraggingAudio
                      ? "border-[#7E961A] bg-[#EDF2DF]"
                      : "border-[#C7D0AE] bg-[#F6F8F0] hover:border-[#90A248] hover:bg-[#EFF3E4]"
                  }`}
                >
                  <UploadCloud className="mb-2 h-5 w-5 text-[#636D45]" />
                  <p className="text-sm font-medium text-[#262C12]">
                    Kéo thả file ghi âm vào đây hoặc{" "}
                    <span className="underline underline-offset-2">
                      chọn từ máy
                    </span>
                  </p>
                  <p className="mt-1 text-xs text-[#636D45]">
                    Tự động nén Mono 16kHz và chia đoạn 14 phút (dưới 20MB/đoạn)
                  </p>
                </div>
              ) : (
                <div className="rounded-xl border border-[#DCE2CB] bg-[#F6F8F0] p-3.5">
                  <div className="flex items-center justify-between gap-3">
                    <div className="flex items-center gap-3 min-w-0">
                      <FileAudio className="h-5 w-5 shrink-0 text-[#39421D]" />
                      <div className="min-w-0">
                        <p className="truncate text-sm font-medium text-[#171B0A]">
                          {audioFile.name}
                        </p>
                        <p className="text-xs text-[#636D45]">
                          {formatFileSize(audioFile.size)} · Sẵn sàng gỡ băng
                        </p>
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
                      aria-label="Xóa file ghi âm"
                      className="rounded-lg p-1.5 text-[#808A64] transition hover:bg-rose-50 hover:text-rose-600"
                    >
                      <Trash2 className="h-4 w-4" />
                    </button>
                  </div>
                  {audioPreviewUrl && (
                    <audio
                      controls
                      src={audioPreviewUrl}
                      className="mt-3 h-8 w-full"
                    />
                  )}
                </div>
              )}
            </div>

            {/* Block B: Word Template (.docx) */}
            <div className="p-5">
              <div className="mb-3 flex items-baseline justify-between gap-2">
                <h2 className="text-sm font-semibold text-[#171B0A]">
                  File mẫu Word (.docx)
                </h2>
                <button
                  type="button"
                  onClick={() => handleUseBuiltInDocx(true)}
                  className="inline-flex items-center gap-1 text-xs font-medium text-[#4E5830] hover:text-[#171B0A] hover:underline"
                >
                  <FileDown className="h-3.5 w-3.5" />
                  <span>Tải mẫu sẵn</span>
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
                  className={`flex cursor-pointer flex-col items-center justify-center rounded-xl border border-dashed px-4 py-5 text-center transition ${
                    isDraggingDocx
                      ? "border-[#7E961A] bg-[#EDF2DF]"
                      : "border-[#C7D0AE] bg-[#F6F8F0] hover:border-[#90A248]"
                  }`}
                >
                  <p className="text-sm font-medium text-[#262C12]">
                    Chọn file biên bản Word (.docx) bất kỳ của công ty
                  </p>
                  <p className="mt-0.5 text-xs text-[#636D45]">
                    Tự thích ứng số cột bảng biểu, giữ nguyên logo và font gốc
                  </p>
                </div>
              ) : (
                <div className="flex flex-col gap-2 rounded-xl border border-[#DCE2CB] bg-[#F6F8F0] px-3.5 py-3 sm:flex-row sm:items-center sm:justify-between">
                  <div className="flex items-start gap-2.5 min-w-0">
                    <FileText className="mt-0.5 h-4.5 w-4.5 shrink-0 text-[#39421D]" />
                    <div className="min-w-0">
                      <p className="truncate text-sm font-medium text-[#171B0A]">
                        {docxFile.name}
                      </p>
                      <p className="mt-0.5 text-xs text-[#636D45]">
                        {formatFileSize(docxFile.size)} ·{" "}
                        {docxStructure.mode === "adaptive"
                          ? `${docxStructure.sections.length} mục nội dung`
                          : `${docxStructure.variables.length} thẻ biến`}
                        {docxStructure.hasAttendeesTable
                          ? ` · Bảng tham dự ${docxStructure.attendeesColumns.length} cột`
                          : ""}
                        {docxStructure.fontSummary ? ` · ${docxStructure.fontSummary}` : ""}
                        {docxStructure.hasActionItemsTable
                          ? ` · Bảng việc ${docxStructure.actionItemsColumns.length} cột`
                          : ""}
                      </p>
                    </div>
                  </div>
                  <div className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      onClick={() => docxInputRef.current?.click()}
                      className="rounded-md px-2.5 py-1 text-xs font-medium text-[#39421D] hover:bg-[#E4EBD4]"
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
                      aria-label="Xóa file mẫu"
                      className="rounded-md p-1.5 text-[#808A64] hover:bg-rose-50 hover:text-rose-600"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                </div>
              )}
            </div>

            {/* Block C: Context & Terminology */}
            <div className="p-5">
              <div className="mb-2 flex items-baseline justify-between gap-2">
                <label
                  htmlFor="context-notes-input"
                  className="text-sm font-semibold text-[#171B0A]"
                >
                  Ngữ cảnh nhân sự &amp; thuật ngữ
                </label>
                <span className="text-xs text-[#808A64]">Tùy chọn</span>
              </div>
              <textarea
                id="context-notes-input"
                rows={3}
                value={contextNotes}
                onChange={(e) => setContextNotes(e.target.value)}
                placeholder="VD: Ngày họp 14/11/2026 tại Nhà máy A. Chủ tọa: Ông Trương Vĩ (张伟 - Giám đốc), Thư ký: Chị Hoa, Xưởng Nhuộm: Anh Dũng, QC: Chị Lan..."
                className="w-full resize-none rounded-xl border border-[#DCE2CB] bg-[#F6F8F0] px-3.5 py-2.5 text-sm leading-relaxed text-[#262C12] placeholder:text-[#808A64] transition focus:border-[#6E8413] focus:bg-white focus:outline-none"
              />
            </div>
          </div>

          {/* RIGHT COLUMN (5 cols): Output Settings + Always-Visible Primary CTA */}
          <div className="lg:col-span-5 rounded-2xl border border-[#DCE2CB] bg-white p-5 space-y-5 lg:sticky lg:top-20">
            {/* Output Language */}
            <div className="space-y-2">
              <label className="block text-sm font-semibold text-[#171B0A]">
                Ngôn ngữ xuất biên bản
              </label>
              <div
                role="radiogroup"
                aria-label="Ngôn ngữ xuất biên bản"
                className="grid grid-cols-3 gap-1 rounded-xl bg-[#EDF1E2] p-1"
              >
                {(
                  [
                    { id: "vi", label: "Tiếng Việt" },
                    { id: "vi-zh", label: "Việt - Trung" },
                    { id: "zh", label: "Tiếng Trung" },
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
                          ? "bg-[#1B220B] text-[#E6F49A] shadow-sm"
                          : "text-[#4E5830] hover:text-[#171B0A]"
                      }`}
                    >
                      {lang.label}
                    </button>
                  );
                })}
              </div>
              <p className="text-xs text-[#636D45]">
                {outputLanguage === "vi-zh"
                  ? "Mỗi ý trình bày theo cặp dòng: Tiếng Việt ở trên, Tiếng Trung ở dưới."
                  : outputLanguage === "zh"
                  ? "Biên tập hoàn toàn bằng Tiếng Trung giản thể hành chính."
                  : "Biên tập hoàn toàn bằng Tiếng Việt hành chính công sở."}
              </p>
            </div>

            {/* Detail Level */}
            <div className="space-y-2 border-t border-[#EBF0DF] pt-4">
              <label className="block text-sm font-semibold text-[#171B0A]">
                Mức độ chi tiết
              </label>
              <div
                role="radiogroup"
                aria-label="Mức độ chi tiết"
                className="grid grid-cols-3 gap-1 rounded-xl bg-[#EDF1E2] p-1"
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
                          ? "bg-white text-[#171B0A] shadow-sm ring-1 ring-[#D3DBBC]"
                          : "text-[#4E5830] hover:text-[#171B0A]"
                      }`}
                    >
                      {item.label}
                    </button>
                  );
                })}
              </div>
            </div>

            {/* Contextual Missing Groq Key Notice right by the Run button */}
            {needsGroqKeyReminder && (
              <div className="flex items-start justify-between gap-3 rounded-xl border border-amber-200 bg-amber-50/90 p-3 text-xs text-amber-900">
                <div className="flex items-start gap-2">
                  <AlertTriangle className="mt-0.5 h-3.5 w-3.5 shrink-0 text-amber-700" />
                  <span>
                    Chế độ <strong>Hybrid</strong> cần <strong>Groq API Key</strong> (
                    <code className="font-mono">gsk_...</code>) để gỡ băng bằng Whisper.
                  </span>
                </div>
                <button
                  type="button"
                  onClick={() => setShowKeyModal(true)}
                  className="shrink-0 rounded-md bg-amber-900 px-2.5 py-1 text-[11px] font-medium text-amber-50 hover:bg-amber-950"
                >
                  Nhập Key
                </button>
              </div>
            )}

            {/* Primary Action + Demo Link */}
            <div className="space-y-2.5 border-t border-[#EBF0DF] pt-4">
              <button
                type="button"
                onClick={handleAnalyze}
                disabled={isAnalyzing}
                className="inline-flex w-full items-center justify-center gap-2 rounded-xl bg-[#BFDB38] px-5 py-3 text-sm font-semibold text-[#171B0A] shadow-sm transition hover:bg-[#B0CC29] focus:outline-none focus:ring-2 focus:ring-[#BFDB38] focus:ring-offset-2 disabled:cursor-not-allowed disabled:opacity-60"
              >
                {isAnalyzing ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" />
                    <span>Đang xử lý...</span>
                  </>
                ) : (
                  <span>Tạo biên bản</span>
                )}
              </button>

              <div className="flex items-center justify-between text-xs text-[#636D45]">
                <span>
                  {processingMode === "hybrid"
                    ? `Whisper → ${geminiModel}`
                    : processingMode === "groq-only"
                    ? `Whisper → ${groqModel}`
                    : `Direct → ${geminiModel}`}
                </span>
                <button
                  type="button"
                  onClick={handleLoadSampleResult}
                  className="font-medium text-[#39421D] underline underline-offset-2 hover:text-[#141809]"
                >
                  Mở bản mẫu (Demo)
                </button>
              </div>
            </div>

            {/* Inline Live Progress inside the right rail */}
            {isAnalyzing && (
              <div className="space-y-3 border-t border-[#EBF0DF] pt-4">
                <div className="flex items-center justify-between text-xs">
                  <span className="font-medium text-[#171B0A]">
                    {currentStage === 1
                      ? "Bước 1/3 · Gỡ băng"
                      : currentStage === 2
                      ? "Bước 2/3 · Tổng hợp NDJSON"
                      : "Bước 3/3 · Đổ vào Word"}
                  </span>
                  <span className="font-mono text-[#636D45]">
                    {currentStage === 1
                      ? `${Math.max(6, Math.round(stagePercent * 0.55))}%`
                      : currentStage === 2
                      ? `${Math.min(92, 55 + Math.round(stagePercent * 0.37))}%`
                      : "98%"}
                  </span>
                </div>
                <div className="h-1.5 w-full overflow-hidden rounded-full bg-[#EDF1E2]">
                  <div
                    className="h-full rounded-full bg-[#8FA81E] transition-all duration-300"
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
                <p className="text-xs leading-relaxed text-[#4E5830]">
                  {analysisStepText}
                </p>
              </div>
            )}
          </div>
        </section>

        {/* SECTION 2: EDITORIAL DOCUMENT STUDIO (APPEARS WHEN RESULT IS READY) */}
        {hasResult && (
          <section
            ref={resultsSectionRef}
            className="scroll-mt-20 rounded-2xl border border-[#DCE2CB] bg-white overflow-hidden"
          >
            {/* Document Studio Toolbar */}
            <div className="flex flex-col gap-3 border-b border-[#E1E7D2] bg-[#F2F5E8]/80 px-5 py-4 sm:flex-row sm:items-center sm:justify-between">
              <div className="flex flex-wrap items-center gap-2">
                <div
                  role="tablist"
                  aria-label="Phần nội dung biên bản"
                  className="inline-flex items-center rounded-lg bg-[#E7ECD9] p-0.5"
                >
                  <button
                    type="button"
                    role="tab"
                    aria-selected={activeEditorTab === "content"}
                    onClick={() => setActiveEditorTab("content")}
                    className={`rounded-md px-3 py-1.5 text-xs font-medium transition ${
                      activeEditorTab === "content"
                        ? "bg-white text-[#171B0A] shadow-sm"
                        : "text-[#4E5830] hover:text-[#171B0A]"
                    }`}
                  >
                    Nội dung ({editableSections.length})
                  </button>
                  <button
                    type="button"
                    role="tab"
                    aria-selected={activeEditorTab === "attendees"}
                    onClick={() => setActiveEditorTab("attendees")}
                    className={`rounded-md px-3 py-1.5 text-xs font-medium transition ${
                      activeEditorTab === "attendees"
                        ? "bg-white text-[#171B0A] shadow-sm"
                        : "text-[#4E5830] hover:text-[#171B0A]"
                    }`}
                  >
                    Tham dự ({attendees.length})
                  </button>
                  <button
                    type="button"
                    role="tab"
                    aria-selected={activeEditorTab === "actions"}
                    onClick={() => setActiveEditorTab("actions")}
                    className={`rounded-md px-3 py-1.5 text-xs font-medium transition ${
                      activeEditorTab === "actions"
                        ? "bg-white text-[#171B0A] shadow-sm"
                        : "text-[#4E5830] hover:text-[#171B0A]"
                    }`}
                  >
                    Công việc ({actionItems.length})
                  </button>
                </div>

                {isDemoResult && (
                  <span className="text-xs text-[#636D45]">
                    · Dữ liệu mẫu (Demo)
                  </span>
                )}
              </div>

              <button
                type="button"
                onClick={handleDownloadDocx}
                className="inline-flex items-center justify-center gap-2 rounded-xl bg-[#BFDB38] px-4 py-2 text-xs font-semibold text-[#171B0A] shadow-sm transition hover:bg-[#B0CC29]"
              >
                <Download className="h-3.5 w-3.5" />
                <span>Tải file .docx</span>
              </button>
            </div>

            {/* LIVE SPEAKER RENAME STRIP (Pairs edit directly with document effect below) */}
            {speakers.length > 0 && (
              <div className="border-b border-[#E1E7D2] bg-white px-5 py-3.5">
                <div className="mb-2 flex flex-wrap items-center justify-between gap-2">
                  <span className="text-xs font-semibold text-[#262C12]">
                    Đổi tên người nói hàng loạt
                  </span>
                  <span className="text-xs text-[#636D45]">
                    {lastReplaceNotice ||
                      "Sửa tên tại đây sẽ tự thay thế trên toàn bộ biên bản và bảng biểu."}
                  </span>
                </div>

                <div className="grid grid-cols-1 gap-2 sm:grid-cols-2 lg:grid-cols-4">
                  {speakers.map((speaker) => {
                    const occurrences = countOccurrencesAll(
                      speaker.appliedLabel
                    );
                    return (
                      <div
                        key={speaker.id}
                        className="rounded-lg border border-[#DCE2CB] bg-[#F6F8F0] px-2.5 py-2"
                      >
                        <div className="flex items-center justify-between gap-1.5 mb-1">
                          <span className="font-mono text-[11px] text-[#636D45]">
                            {speaker.id}
                          </span>
                          <span className="text-[11px] text-[#636D45]">
                            {occurrences} lần
                          </span>
                        </div>
                        <input
                          type="text"
                          value={speaker.label}
                          onFocus={() => handleSpeakerFocus(speaker)}
                          onChange={(e) =>
                            handleSpeakerNameChange(speaker.id, e.target.value)
                          }
                          onBlur={() => handleSpeakerBlur(speaker.id)}
                          title={speaker.evidence}
                          placeholder="Nhập tên..."
                          className="w-full rounded border border-[#DCE2CB] bg-white px-2 py-1 text-xs font-medium text-[#171B0A] focus:border-[#6E8413] focus:outline-none"
                        />
                        <p className="mt-1 truncate text-[11px] text-[#636D45]">
                          {speaker.evidence}
                        </p>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}

            {/* TAB 1: PAPER DOCUMENT CONTENT */}
            {activeEditorTab === "content" && (
              <div className="divide-y divide-[#EDF1E2] px-5 py-2 sm:px-8">
                {editableSections.map((sec) => (
                  <div key={sec.id} className="py-4">
                    <div className="mb-1.5 flex items-baseline justify-between gap-2">
                      <label
                        htmlFor={`field-${sec.id}`}
                        className="text-xs font-semibold text-[#262C12]"
                      >
                        {sec.label}
                      </label>
                      <span className="font-mono text-[11px] text-[#808A64]">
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
            )}

            {/* TAB 2: ATTENDEES TABLE */}
            {activeEditorTab === "attendees" && (
              <div className="p-5 space-y-3">
                <div className="flex items-center justify-between">
                  <p className="text-xs text-[#636D45]">
                    Tự động thêm hoặc bớt dòng cho khớp bảng Thành phần tham dự trong file Word.
                  </p>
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
                    className="inline-flex shrink-0 whitespace-nowrap items-center gap-1 rounded-lg border border-[#DCE2CB] bg-white px-3 py-1.5 text-xs font-medium text-[#39421D] hover:bg-[#F2F5E8]"
                  >
                    <Plus className="h-3.5 w-3.5" />
                    <span>Thêm người</span>
                  </button>
                </div>

                <div className="overflow-x-auto rounded-xl border border-[#DCE2CB]">
                  <table className="min-w-[680px] w-full divide-y divide-[#E1E7D2] text-left text-sm">
                    <thead className="bg-[#F6F8F0] text-xs font-medium text-[#4E5830]">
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
                    <tbody className="divide-y divide-[#EDF1E2] bg-white">
                      {attendees.map((row, idx) => (
                        <tr key={idx} className="hover:bg-[#F6F8F0]/70">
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
                              className="w-full rounded border border-[#DCE2CB] px-2 py-1 text-center text-xs focus:border-[#6E8413] focus:outline-none"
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
                              className="w-full rounded border border-[#DCE2CB] px-2.5 py-1 text-xs font-medium focus:border-[#6E8413] focus:outline-none"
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
                              className="w-full rounded border border-[#DCE2CB] px-2.5 py-1 text-xs focus:border-[#6E8413] focus:outline-none"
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
                              className="w-full rounded border border-[#DCE2CB] px-2.5 py-1 text-xs focus:border-[#6E8413] focus:outline-none"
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
                              className="rounded p-1 text-[#808A64] hover:bg-rose-50 hover:text-rose-600"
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
            )}

            {/* TAB 3: ACTION ITEMS TABLE */}
            {activeEditorTab === "actions" && (
              <div className="p-5 space-y-3">
                <div className="flex items-center justify-between">
                  <p className="text-xs text-[#636D45]">
                    Tự động co giãn số dòng và khớp số cột bảng Công việc trong file Word.
                  </p>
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
                    className="inline-flex shrink-0 whitespace-nowrap items-center gap-1 rounded-lg border border-[#DCE2CB] bg-white px-3 py-1.5 text-xs font-medium text-[#39421D] hover:bg-[#F2F5E8]"
                  >
                    <Plus className="h-3.5 w-3.5" />
                    <span>Thêm đầu việc</span>
                  </button>
                </div>

                <div className="overflow-x-auto rounded-xl border border-[#DCE2CB]">
                  <table className="min-w-[820px] w-full divide-y divide-[#E1E7D2] text-left text-sm">
                    <thead className="bg-[#F6F8F0] text-xs font-medium text-[#4E5830]">
                      <tr>
                        <th className="px-3 py-2.5 w-14 text-center">STT</th>
                        <th className="px-3 py-2.5 w-52">
                          Bộ phận phụ trách / 负责部门
                        </th>
                        <th className="px-3 py-2.5">
                          Nội dung công việc / 工作内容
                        </th>
                        <th className="px-3 py-2.5 w-32">Thời hạn</th>
                        <th className="px-3 py-2.5 w-44">Ghi chú / 备注</th>
                        <th className="px-3 py-2.5 w-12 text-center">Xóa</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#EDF1E2] bg-white">
                      {actionItems.map((item, idx) => (
                        <tr key={idx} className="hover:bg-[#F6F8F0]/70 align-top">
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
                              className="w-full rounded border border-[#DCE2CB] px-2 py-1 text-center text-xs focus:border-[#6E8413] focus:outline-none"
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
                              className="w-full min-h-[4.5rem] rounded border border-[#DCE2CB] px-2.5 py-1.5 text-xs font-medium leading-relaxed focus:border-[#6E8413] focus:outline-none"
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
                              className="w-full min-h-[4.5rem] rounded border border-[#DCE2CB] px-2.5 py-1.5 text-xs leading-relaxed focus:border-[#6E8413] focus:outline-none"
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
                              className="w-full rounded border border-[#DCE2CB] px-2.5 py-1 text-xs focus:border-[#6E8413] focus:outline-none"
                            />
                          </td>
                          <td className="px-3 py-2">
                            <textarea
                              rows={2}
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
                              className="w-full min-h-[3.25rem] rounded border border-[#DCE2CB] px-2.5 py-1.5 text-xs leading-relaxed focus:border-[#6E8413] focus:outline-none"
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
                              className="rounded p-1 text-[#808A64] hover:bg-rose-50 hover:text-rose-600"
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
            )}

            {/* Document Footer Export Bar */}
            <div className="flex flex-col items-start justify-between gap-3 border-t border-[#E1E7D2] bg-[#F2F5E8]/80 px-5 py-3.5 sm:flex-row sm:items-center">
              <p className="text-xs text-[#636D45]">
                Giữ nguyên header, logo, khung bảng, font &amp; cỡ chữ{docxStructure?.fontSummary ? ` (${docxStructure.fontSummary})` : ""} của{" "}
                <strong className="font-medium text-[#262C12]">
                  {docxFile?.name}
                </strong>
                .
              </p>
              <button
                type="button"
                onClick={handleDownloadDocx}
                className="inline-flex w-full sm:w-auto items-center justify-center gap-2 rounded-xl bg-[#BFDB38] px-4 py-2 text-xs font-semibold text-[#171B0A] shadow-sm transition hover:bg-[#B0CC29]"
              >
                <Download className="h-3.5 w-3.5" />
                <span>Tải file .docx</span>
              </button>
            </div>
          </section>
        )}
      </main>

      <footer className="border-t border-[#DCE2CB]/70 py-4">
        <div className="mx-auto flex max-w-6xl flex-col items-center justify-between gap-1 px-4 text-xs text-[#636D45] sm:flex-row sm:px-6">
          <p>SmartMinutes AI · Chạy hoàn toàn trên trình duyệt</p>
          <p>Groq Whisper + Gemini / Groq NDJSON · Ghi âm tới 2 tiếng</p>
        </div>
      </footer>
    </div>
  );
}
