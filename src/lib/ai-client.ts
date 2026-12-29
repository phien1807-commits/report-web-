import { GoogleGenAI } from "@google/genai";
import type { AttendeeRow, ActionItemRow } from "./docx-utils";
import {
  chunkAndCompressAudio,
  formatTimestamp,
  type AudioChunk,
} from "./audioChunker";
import {
  getCachedTranscript,
  makeAudioFingerprint,
  saveCachedTranscript,
} from "./transcript-cache";

export type ProviderId = "gemini" | "groq";
export type ProcessingMode = "hybrid" | "gemini-only" | "groq-only";

export interface ModelOption {
  id: string;
  name: string;
  provider: ProviderId;
  description?: string;
}

export interface AnalyzeClientParams {
  mode: ProcessingMode;
  geminiModelId: string;
  groqModelId: string;
  detailLevel: string;
  outputLanguage: string;
  contextNotes: string;
  rawStructureSummary: string;
  variables: string[];
  audioFile: File;
  apiKeys: Record<ProviderId, string>;
  forceRetranscribe?: boolean;
  onProgress?: (stage: 1 | 2 | 3, percent: number, text: string) => void;
}

export interface AnalyzeClientResult {
  speakers: { id: string; label: string; evidence: string }[];
  attendees: AttendeeRow[];
  actionItems: ActionItemRow[];
  fields: Record<string, string>;
  meta: {
    usedCachedTranscript: boolean;
    transcriptionEngine: string;
    synthesisEngine: string;
    chunkCount: number;
    fallbackNotes: string[];
  };
}

interface WhisperSegment {
  start: number;
  end: number;
  text: string;
}

interface ChunkTranscript {
  index: number;
  startSec: number;
  endSec: number;
  overlapSec: number;
  segments: WhisperSegment[];
  rawText: string;
  engine: "groq-whisper" | "gemini-fallback";
}

export const DEFAULT_GEMINI_MODELS: ModelOption[] = [
  {
    id: "gemini-2.5-flash",
    name: "Gemini 2.5 Flash (Khuyên dùng)",
    provider: "gemini",
  },
  {
    id: "gemini-flash-latest",
    name: "Gemini Flash Latest",
    provider: "gemini",
  },
  {
    id: "gemini-2.5-pro",
    name: "Gemini 2.5 Pro",
    provider: "gemini",
  },
  {
    id: "gemini-2.0-flash",
    name: "Gemini 2.0 Flash",
    provider: "gemini",
  },
];

export const DEFAULT_GROQ_MODELS: ModelOption[] = [
  {
    id: "qwen/qwen3-32b",
    name: "Qwen3 32B (Tối ưu Việt - Trung)",
    provider: "groq",
  },
  {
    id: "llama-3.3-70b-versatile",
    name: "Llama 3.3 70B Versatile",
    provider: "groq",
  },
  {
    id: "meta-llama/llama-4-scout-17b-16e-instruct",
    name: "Llama 4 Scout 17B",
    provider: "groq",
  },
];

const GROQ_WHISPER_MODEL = "whisper-large-v3-turbo";
const GROQ_FALLBACK_LLM_MODELS = ["qwen/qwen3-32b", "llama-3.3-70b-versatile"];
const GEMINI_FIRST_BYTE_TIMEOUT_MS = 15_000;
const WHISPER_MAX_CONCURRENCY = 2;
const WHISPER_BACKOFF_MS = [3000, 6000, 12000];

const META_FIELD_IDS = new Set([
  "ten_cuoc_hop",
  "thoi_gian_dia_diem",
  "chu_toa",
  "thu_ky",
]);

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function resolveAudioMimeType(fileName: string, browserMimeType?: string): string {
  const ext = "." + (fileName.split(".").pop()?.toLowerCase() || "");
  switch (ext) {
    case ".mp3":
      return "audio/mpeg";
    case ".m4a":
      return "audio/mp4";
    case ".wav":
      return "audio/wav";
    case ".ogg":
      return "audio/ogg";
    case ".mp4":
      return "video/mp4";
    default:
      return browserMimeType || "audio/mpeg";
  }
}

async function blobToBase64(blob: Blob): Promise<string> {
  const arrayBuffer = await blob.arrayBuffer();
  const bytes = new Uint8Array(arrayBuffer);
  const chunkSize = 0x8000;
  let binary = "";
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, Math.min(i + chunkSize, bytes.length));
    binary += String.fromCharCode(...slice);
  }
  return btoa(binary);
}

function getDetailLevelInstruction(detailLevel: string): string {
  switch (detailLevel) {
    case "concise":
      return `MỨC ĐỘ CHI TIẾT: "Tóm tắt ngắn gọn"
- Chỉ chắt lọc các ý chính đã thống nhất/chốt lại, các con số/số liệu sản xuất cốt lõi và danh sách đầu việc cần làm (kèm bộ phận phụ trách & thời hạn).
- Trình bày súc tích, cô đọng nhất có thể.`;
    case "detailed":
      return `MỨC ĐỘ CHI TIẾT: "Chi tiết"
- Giữ lại đầy đủ các lập luận, góc nhìn, nguyên nhân sự cố, lý do đồng ý hoặc phản đối của từng bộ phận/thành viên và toàn bộ diễn biến thảo luận theo trình tự mạch lạc.
- Tuyệt đối không ghi chép kiểu văn nói thô; phải biên tập lại sang văn phong hành chính doanh nghiệp/nhà máy chuẩn mực.`;
    case "standard":
    default:
      return `MỨC ĐỘ CHI TIẾT: "Tiêu chuẩn"
- Tóm tắt mạch lạc theo từng chủ đề/nội dung thảo luận trong cuộc họp.
- Ghi rõ các ý kiến đóng góp chính của từng người/bộ phận phát biểu và kết luận/phương án chốt lại của từng chủ đề.`;
  }
}

function getLanguageInstruction(outputLanguage: string): string {
  switch (outputLanguage) {
    case "vi":
      return `NGÔN NGỮ XUẤT BIÊN BẢN: "Tiếng Việt"
- Toàn bộ nội dung biên bản, bảng thành phần tham dự và bảng công việc trình bày bằng Tiếng Việt chuẩn hành chính công sở.`;
    case "zh":
      return `NGÔN NGỮ XUẤT BIÊN BẢN: "Tiếng Trung (中文)"
- Toàn bộ nội dung biên bản, bảng thành phần tham dự và bảng công việc dịch và biên tập sang Tiếng Trung giản thể (简体中文) chuẩn văn phong hành chính doanh nghiệp / nhà máy sản xuất.`;
    case "vi-zh":
    default:
      return `NGÔN NGỮ XUẤT BIÊN BẢN: "Song ngữ Việt - Trung (越中双语 - Chuẩn Văn phòng / Nhà máy)"
- Dịch thuật chuẩn xác 100% các thuật ngữ chuyên ngành sản xuất, nhà máy, dệt nhuộm (染整/纺织), quản lý chất lượng (QC/QA/品质), đơn hàng (PO/订单), máy móc thiết bị, kho vận và hành chính nhân sự.
- QUY TẮC TRÌNH BÀY SONG NGỮ BẮT BUỘC:
  1. Tiêu đề mục lớn trình bày trên CÙNG MỘT DÒNG cách nhau bằng dấu gạch chéo:
     Ví dụ: "1. Tình hình tiến độ sản xuất / 生产进度情况"
  2. Các gạch đầu dòng nội dung trình bày THEO CẶP DÒNG: dòng trên là câu tiếng Việt hoàn chỉnh (bắt đầu bằng "- "), dòng ngay bên dưới là bản dịch tiếng Trung tương ứng (KHÔNG lặp dấu gạch đầu dòng ở dòng tiếng Trung):
     Ví dụ:
     - Bộ phận Nhuộm báo cáo đã hoàn thành 95% sản lượng đơn hàng tháng 11, tỷ lệ hàng đạt chuẩn A đạt 98.5%.
       染整部报告已完成11月份订单产量的95%，A级品率达98.5%。
  3. Các cột và ô trong Bảng Thành phần tham dự và Bảng Công việc cần thực hiện ĐỀU trình bày song ngữ "Tiếng Việt / 中文" (hoặc dòng trên Tiếng Việt, dòng dưới Tiếng Trung).`;
  }
}

export async function fetchProviderModelsClient(
  provider: ProviderId,
  apiKey: string
): Promise<ModelOption[]> {
  const trimmedKey = apiKey.trim();

  if (provider === "gemini") {
    if (!trimmedKey) {
      throw new Error("Nhập Gemini API Key trong Cài đặt trước khi làm mới.");
    }
    const res = await fetch(
      `https://generativelanguage.googleapis.com/v1beta/models?key=${encodeURIComponent(
        trimmedKey
      )}`
    );
    if (!res.ok) {
      const errData = await res.json().catch(() => ({}));
      throw new Error(
        errData?.error?.message || `Gemini API trả về mã lỗi ${res.status}`
      );
    }
    const data = await res.json();
    const rawModels: Array<{
      name?: string;
      displayName?: string;
      description?: string;
      supportedGenerationMethods?: string[];
    }> = data.models || [];

    const fetched: ModelOption[] = [];
    const seen = new Set<string>();

    for (const model of rawModels) {
      const id = (model.name || "").replace(/^models\//, "");
      if (!id || seen.has(id)) continue;
      const lower = id.toLowerCase();
      if (!lower.includes("gemini")) continue;
      if (
        lower.includes("embedding") ||
        lower.includes("imagen") ||
        lower.includes("veo") ||
        lower.includes("aqa") ||
        lower.includes("tts")
      ) {
        continue;
      }
      const methods = model.supportedGenerationMethods || [];
      if (methods.length > 0 && !methods.includes("generateContent")) {
        continue;
      }
      seen.add(id);
      fetched.push({
        id,
        name: model.displayName ? `${model.displayName} (${id})` : id,
        provider: "gemini",
        description: model.description,
      });
    }

    const preferredOrder = ["gemini-2.5-flash", "gemini-flash-latest", "gemini-2.5-pro"];
    fetched.sort((a, b) => {
      const ia = preferredOrder.indexOf(a.id);
      const ib = preferredOrder.indexOf(b.id);
      if (ia !== -1 && ib !== -1) return ia - ib;
      if (ia !== -1) return -1;
      if (ib !== -1) return 1;
      return b.id.localeCompare(a.id);
    });

    return fetched.length > 0 ? fetched : DEFAULT_GEMINI_MODELS;
  }

  if (provider === "groq") {
    if (!trimmedKey) {
      throw new Error("Nhập Groq API Key trong Cài đặt trước khi làm mới.");
    }
    const res = await fetch("https://api.groq.com/openai/v1/models", {
      headers: { Authorization: `Bearer ${trimmedKey}` },
    });
    if (!res.ok) {
      const errData = await res.json().catch(() => ({}));
      throw new Error(
        errData?.error?.message || `Groq API trả về mã lỗi ${res.status}`
      );
    }
    const data = await res.json();
    const rawModels: Array<{ id?: string; active?: boolean }> = data.data || [];

    const fetched: ModelOption[] = [];
    const seen = new Set<string>();

    for (const m of rawModels) {
      const id = m.id || "";
      if (!id || seen.has(id) || m.active === false) continue;
      const lower = id.toLowerCase();
      if (
        lower.includes("whisper") ||
        lower.includes("guard") ||
        lower.includes("tts") ||
        lower.includes("playai") ||
        lower.includes("safeguard") ||
        lower.includes("orpheus")
      ) {
        continue;
      }
      seen.add(id);
      fetched.push({
        id,
        name: id,
        provider: "groq",
      });
    }

    const preferredOrder = [
      "qwen/qwen3-32b",
      "llama-3.3-70b-versatile",
      "meta-llama/llama-4-scout-17b-16e-instruct",
    ];
    fetched.sort((a, b) => {
      const ia = preferredOrder.indexOf(a.id);
      const ib = preferredOrder.indexOf(b.id);
      if (ia !== -1 && ib !== -1) return ia - ib;
      if (ia !== -1) return -1;
      if (ib !== -1) return 1;
      return a.id.localeCompare(b.id);
    });

    return fetched.length > 0 ? fetched : DEFAULT_GROQ_MODELS;
  }

  throw new Error("Nhà cung cấp AI không hợp lệ.");
}

/**
 * Transcribes a single audio chunk using Groq Whisper (whisper-large-v3-turbo)
 * with Exponential Backoff (3s -> 6s -> 12s) on 429 / 5xx errors.
 */
async function transcribeChunkWithGroq(
  chunk: AudioChunk,
  groqKey: string,
  contextHint: string,
  onRetryNotice?: (msg: string) => void
): Promise<ChunkTranscript> {
  let lastError: Error | null = null;

  for (let attempt = 0; attempt <= WHISPER_BACKOFF_MS.length; attempt++) {
    try {
      const form = new FormData();
      form.append("file", chunk.blob, chunk.fileName);
      form.append("model", GROQ_WHISPER_MODEL);
      form.append("response_format", "verbose_json");
      form.append("temperature", "0");
      if (contextHint) {
        form.append("prompt", contextHint);
      }

      const res = await fetch("https://api.groq.com/openai/v1/audio/transcriptions", {
        method: "POST",
        headers: {
          Authorization: `Bearer ${groqKey}`,
        },
        body: form,
      });

      if (res.ok) {
        const data = await res.json();
        const rawSegments: Array<{ start?: number; end?: number; text?: string }> =
          Array.isArray(data.segments) ? data.segments : [];

        const segments: WhisperSegment[] = rawSegments
          .map((seg) => ({
            start: chunk.startSec + Number(seg.start || 0),
            end: chunk.startSec + Number(seg.end || 0),
            text: String(seg.text || "").trim(),
          }))
          .filter((seg) => seg.text.length > 0);

        return {
          index: chunk.index,
          startSec: chunk.startSec,
          endSec: chunk.endSec,
          overlapSec: chunk.overlapSec,
          segments,
          rawText: String(data.text || "").trim(),
          engine: "groq-whisper",
        };
      }

      const errBody = await res.json().catch(() => ({}));
      const errMsg =
        errBody?.error?.message || `Groq Whisper lỗi HTTP ${res.status}`;
      const isRetryable = res.status === 429 || res.status >= 500;

      if (isRetryable && attempt < WHISPER_BACKOFF_MS.length) {
        const waitMs = WHISPER_BACKOFF_MS[attempt];
        onRetryNotice?.(
          `Đoạn ${chunk.index + 1}/${chunk.total} gặp mã ${res.status}, tự thử lại sau ${
            waitMs / 1000
          }s (lần ${attempt + 1}/3)...`
        );
        await sleep(waitMs);
        continue;
      }

      throw new Error(errMsg);
    } catch (err) {
      lastError = err instanceof Error ? err : new Error(String(err));
      const isNetworkErr =
        lastError.message.includes("Failed to fetch") ||
        lastError.message.includes("NetworkError");
      if (isNetworkErr && attempt < WHISPER_BACKOFF_MS.length) {
        const waitMs = WHISPER_BACKOFF_MS[attempt];
        onRetryNotice?.(
          `Đoạn ${chunk.index + 1}/${chunk.total} mất kết nối, tự thử lại sau ${
            waitMs / 1000
          }s (lần ${attempt + 1}/3)...`
        );
        await sleep(waitMs);
        continue;
      }
      if (attempt >= WHISPER_BACKOFF_MS.length || !isNetworkErr) {
        break;
      }
    }
  }

  throw lastError || new Error(`Gỡ băng thất bại tại đoạn ${chunk.index + 1}.`);
}

/**
 * Fallback transcription for a SINGLE failed chunk using Gemini v1beta inline audio.
 */
async function transcribeSingleChunkWithGeminiFallback(
  chunk: AudioChunk,
  geminiKey: string,
  geminiModelId: string,
  contextNotes: string
): Promise<ChunkTranscript> {
  const base64Audio = await blobToBase64(chunk.blob);
  const modelToUse = geminiModelId || "gemini-2.5-flash";

  const res = await fetch(
    `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(
      modelToUse
    )}:generateContent?key=${encodeURIComponent(geminiKey)}`,
    {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        contents: [
          {
            role: "user",
            parts: [
              {
                inlineData: {
                  mimeType: chunk.mimeType || "audio/mpeg",
                  data: base64Audio,
                },
              },
              {
                text: `Hãy gỡ băng nguyên văn đoạn ghi âm cuộc họp này (bắt đầu từ mốc ${formatTimestamp(
                  chunk.startSec
                )}). Giữ nguyên ngôn ngữ gốc (Tiếng Việt / Tiếng Trung nếu có), không tóm tắt, không thêm lời giải thích. Ngữ cảnh: ${
                  contextNotes || "Cuộc họp doanh nghiệp / nhà máy"
                }.`,
              },
            ],
          },
        ],
        generationConfig: {
          temperature: 0.1,
        },
      }),
    }
  );

  if (!res.ok) {
    const errData = await res.json().catch(() => ({}));
    throw new Error(
      errData?.error?.message || `Gemini fallback lỗi HTTP ${res.status}`
    );
  }

  const data = await res.json();
  const text: string =
    data?.candidates?.[0]?.content?.parts
      ?.map((p: { text?: string }) => p.text || "")
      .join("")
      .trim() || "";

  return {
    index: chunk.index,
    startSec: chunk.startSec,
    endSec: chunk.endSec,
    overlapSec: chunk.overlapSec,
    segments: text
      ? [{ start: chunk.startSec, end: chunk.endSec, text }]
      : [],
    rawText: text,
    engine: "gemini-fallback",
  };
}

/**
 * Removes duplicate overlap phrases at the boundary between two consecutive chunk texts.
 */
function stripBoundaryOverlapText(prevText: string, nextText: string): string {
  const prevWords = prevText.trim().split(/\s+/).filter(Boolean);
  const nextWords = nextText.trim().split(/\s+/).filter(Boolean);
  if (prevWords.length < 3 || nextWords.length < 3) return nextText;

  const normalize = (w: string) =>
    w
      .toLowerCase()
      .replace(/[.,!?;:"'()\[\]—–-]/g, "")
      .trim();

  const maxCheck = Math.min(20, prevWords.length, nextWords.length);
  for (let len = maxCheck; len >= 3; len--) {
    let matched = true;
    for (let i = 0; i < len; i++) {
      const a = normalize(prevWords[prevWords.length - len + i]);
      const b = normalize(nextWords[i]);
      if (!a || a !== b) {
        matched = false;
        break;
      }
    }
    if (matched) {
      return nextWords.slice(len).join(" ").trim();
    }
  }
  return nextText;
}

/**
 * Merges ordered chunk transcripts chronologically [00:00] -> [120:00]
 * while deduplicating the 10-second overlap region.
 */
function mergeChunkTranscripts(orderedChunks: ChunkTranscript[]): string {
  const lines: string[] = [];
  let prevEndSec = 0;
  let lastAppendedText = "";

  for (let i = 0; i < orderedChunks.length; i++) {
    const chunk = orderedChunks[i];
    const cutoffSec = i === 0 ? -1 : Math.max(chunk.startSec, prevEndSec - 1.5);

    if (chunk.segments.length > 0) {
      for (const seg of chunk.segments) {
        const midpoint = (seg.start + seg.end) / 2;
        if (i > 0 && midpoint < cutoffSec) {
          continue;
        }
        let cleaned = seg.text.trim();
        if (!cleaned) continue;

        if (i > 0 && seg.start <= chunk.startSec + chunk.overlapSec + 2 && lastAppendedText) {
          cleaned = stripBoundaryOverlapText(lastAppendedText, cleaned);
        }
        if (!cleaned) continue;

        lines.push(`[${formatTimestamp(seg.start)}] ${cleaned}`);
        lastAppendedText = cleaned;
      }
    } else if (chunk.rawText) {
      let cleaned = chunk.rawText.trim();
      if (i > 0 && lastAppendedText) {
        cleaned = stripBoundaryOverlapText(lastAppendedText, cleaned);
      }
      if (cleaned) {
        lines.push(`[${formatTimestamp(chunk.startSec)}] ${cleaned}`);
        lastAppendedText = cleaned;
      }
    }

    prevEndSec = Math.max(prevEndSec, chunk.endSec);
  }

  return lines.join("\n");
}

function buildNdjsonSystemInstruction(params: {
  detailLevel: string;
  outputLanguage: string;
  variables: string[];
}): string {
  const detailInstruction = getDetailLevelInstruction(params.detailLevel);
  const languageInstruction = getLanguageInstruction(params.outputLanguage);

  return `Bạn là một Thư ký cuộc họp cao cấp, chuyên gia biên phiên dịch Việt - Trung (越中高级会议秘书与同声传译专家) làm việc tại các Tập đoàn, Văn phòng và Nhà máy sản xuất.

NHIỆM VỤ:
Phân tích toàn bộ nội dung cuộc họp, kết hợp "Ngữ cảnh nhân sự & Ghi chú bổ sung" và "Cấu trúc biểu mẫu Word (.docx)" để xuất biên bản họp hoàn chỉnh.

NGUYÊN TẮC BIÊN TẬP:
1. LỌC NHIỄU & VĂN PHONG HÀNH CHÍNH:
   - Loại bỏ tiếng ậm ừ, câu nói lặp lại, nhiễu xưởng và chuyện ngoài lề.
   - Biên tập sang văn phong hành chính doanh nghiệp mạch lạc, rõ ràng.
   - ${detailInstruction}

2. NGÔN NGỮ & TRÌNH BÀY SONG NGỮ VIỆT - TRUNG:
   - ${languageInstruction}

3. NHẬN DIỆN NGƯỜI NÓI & BẢNG BIỂU:
   - Phân biệt Chủ tọa (主持人), Thư ký (记录人) và các Trưởng bộ phận/Thành viên phát biểu.
   - Dùng nhất quán nhãn "label" của mỗi "speaker" xuyên suốt toàn bộ nội dung và bảng biểu.

4. ĐỊNH DẠNG ĐẦU RA BẮT BUỘC — NDJSON (Newline-Delimited JSON):
   - CHỈ trả về các dòng JSON hợp lệ (mỗi dòng đúng 01 JSON object, KHÔNG dùng markdown \`\`\`, KHÔNG bọc mảng [], KHÔNG thêm lời giải thích).
   - Các loại dòng (trường "type") được phép:
     1) Thông tin đầu mục:
        {"type":"meta","field":"ten_cuoc_hop","value":"..."}
     2) Danh sách người nói (để hỗ trợ đổi tên hàng loạt):
        {"type":"speaker","id":"speaker_1","label":"...","evidence":"..."}
     3) Thành phần tham dự (mỗi người 1 dòng):
        {"type":"attendee","stt":"1","name":"...","roleAndDept":"...","note":"..."}
     4) Nội dung các mục / trường biến của biểu mẫu:
        {"type":"section","field":"noi_dung_thao_luan","value":"..."}
     5) Công việc cần thực hiện (mỗi đầu việc 1 dòng):
        {"type":"action","stt":"1","department":"...","taskContent":"...","deadline":"...","note":"..."}
   - BẮT BUỘC xuất đầy đủ 100% các trường khóa sau (dùng "meta" hoặc "section"): ${JSON.stringify(
     params.variables
   )}.
   - Trong giá trị chuỗi JSON, dùng \\n để xuống dòng (tuyệt đối không xuống dòng thô bên trong 1 object NDJSON).`;
}

function buildNdjsonUserPrompt(params: {
  contextNotes: string;
  rawStructureSummary: string;
  variables: string[];
  transcript?: string;
}): string {
  const base = `Hãy phân tích cuộc họp và xuất kết quả theo đúng chuẩn NDJSON từng dòng (meta, speaker, attendee, section, action).

THÔNG TIN NGỮ CẢNH NHÂN SỰ & GHI CHÚ BỔ SUNG:
${params.contextNotes || "(Không có ghi chú bổ sung - hãy tự nhận diện từ nội dung cuộc họp)"}

CẤU TRÚC FILE BIÊN BẢN MẪU (.DOCX) CỦA CÔNG TY:
${params.rawStructureSummary || "Mẫu biên bản họp công ty tiêu chuẩn."}

DANH SÁCH CÁC TRƯỜNG CẦN ĐIỀN:
${params.variables
  .map((v, idx) => `${idx + 1}. "${v}" (${META_FIELD_IDS.has(v) ? "meta" : "section"})`)
  .join("\n")}`;

  if (params.transcript) {
    return `${base}

BẢN GỠ BĂNG THÔ CUỘC HỌP (THEO MỐC THỜI GIAN):
${params.transcript}`;
  }

  return base;
}

/**
 * Calls Gemini v1beta streamGenerateContent (SSE) with a strict 15-second first-response timeout.
 * Throws a tagged fallback-eligible error on 429, 503, or >15s hang.
 */
async function synthesizeWithGeminiV1Beta(params: {
  apiKey: string;
  modelId: string;
  systemInstruction: string;
  userPrompt: string;
  audioFileData?: { fileUri: string; mimeType: string };
  timeoutMs?: number;
}): Promise<string> {
  const {
    apiKey,
    modelId,
    systemInstruction,
    userPrompt,
    audioFileData,
    timeoutMs = GEMINI_FIRST_BYTE_TIMEOUT_MS,
  } = params;

  const controller = new AbortController();
  let gotFirstChunk = false;
  let timedOut = false;

  const timeoutHandle = setTimeout(() => {
    if (!gotFirstChunk) {
      timedOut = true;
      controller.abort();
    }
  }, timeoutMs);

  const userParts: Array<Record<string, unknown>> = [];
  if (audioFileData) {
    userParts.push({
      fileData: {
        fileUri: audioFileData.fileUri,
        mimeType: audioFileData.mimeType,
      },
    });
  }
  userParts.push({ text: userPrompt });

  const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(
    modelId
  )}:streamGenerateContent?alt=sse&key=${encodeURIComponent(apiKey)}`;

  try {
    const res = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      signal: controller.signal,
      body: JSON.stringify({
        systemInstruction: {
          parts: [{ text: systemInstruction }],
        },
        contents: [
          {
            role: "user",
            parts: userParts,
          },
        ],
        generationConfig: {
          temperature: 0.2,
        },
      }),
    });

    if (!res.ok) {
      const errData = await res.json().catch(() => ({}));
      const msg = errData?.error?.message || `Gemini v1beta lỗi HTTP ${res.status}`;
      const err = new Error(msg) as Error & { status?: number; shouldFallback?: boolean };
      err.status = res.status;
      err.shouldFallback = res.status === 429 || res.status === 503 || res.status >= 500;
      throw err;
    }

    if (!res.body) {
      throw new Error("Gemini không trả về luồng dữ liệu.");
    }

    const reader = res.body.getReader();
    const decoder = new TextDecoder("utf-8");
    let sseBuffer = "";
    const textChunks: string[] = [];

    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      if (!gotFirstChunk) {
        gotFirstChunk = true;
        clearTimeout(timeoutHandle);
      }
      sseBuffer += decoder.decode(value, { stream: true });

      const events = sseBuffer.split(/\r?\n\r?\n/);
      sseBuffer = events.pop() || "";

      for (const evt of events) {
        const dataLines = evt
          .split(/\r?\n/)
          .filter((l) => l.startsWith("data:"))
          .map((l) => l.slice(5).trim());

        for (const payload of dataLines) {
          if (!payload || payload === "[DONE]") continue;
          try {
            const parsed = JSON.parse(payload);
            const parts = parsed?.candidates?.[0]?.content?.parts || [];
            for (const p of parts) {
              if (typeof p.text === "string") {
                textChunks.push(p.text);
              }
            }
          } catch {
            // Ignore partial SSE JSON
          }
        }
      }
    }

    return textChunks.join("").trim();
  } catch (err) {
    if (timedOut) {
      const timeoutErr = new Error(
        `Gemini không phản hồi sau ${Math.round(timeoutMs / 1000)} giây.`
      ) as Error & { shouldFallback?: boolean };
      timeoutErr.shouldFallback = true;
      throw timeoutErr;
    }
    throw err;
  } finally {
    clearTimeout(timeoutHandle);
  }
}

/**
 * Calls Groq Chat Completions API for Step 2 NDJSON synthesis
 * (defaults to qwen/qwen3-32b and falls back to llama-3.3-70b-versatile if unavailable).
 */
async function synthesizeWithGroqLlm(params: {
  apiKey: string;
  preferredModelId: string;
  systemInstruction: string;
  userPrompt: string;
}): Promise<{ text: string; usedModel: string }> {
  const { apiKey, preferredModelId, systemInstruction, userPrompt } = params;
  const candidateModels = Array.from(
    new Set([preferredModelId, ...GROQ_FALLBACK_LLM_MODELS].filter(Boolean))
  );

  let lastErr: Error | null = null;

  for (const modelId of candidateModels) {
    const res = await fetch("https://api.groq.com/openai/v1/chat/completions", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Authorization: `Bearer ${apiKey}`,
      },
      body: JSON.stringify({
        model: modelId,
        messages: [
          { role: "system", content: systemInstruction },
          { role: "user", content: userPrompt },
        ],
        temperature: 0.2,
      }),
    });

    if (res.ok) {
      const data = await res.json();
      const rawText: string = data?.choices?.[0]?.message?.content || "";
      return { text: rawText, usedModel: modelId };
    }

    const errData = await res.json().catch(() => ({}));
    const msg = errData?.error?.message || `Groq LLM (${modelId}) lỗi HTTP ${res.status}`;
    lastErr = new Error(msg);

    // Try next available Groq model if this model is unavailable or rate-limited
    if (res.status === 404 || res.status === 400 || res.status === 429 || res.status >= 500) {
      continue;
    }
    throw lastErr;
  }

  throw lastErr || new Error("Không thể tổng hợp bằng Groq LLM.");
}

/**
 * Parses NDJSON lines (`meta`, `speaker`, `attendee`, `section`, `action`)
 * with resilient cleanup for Qwen `<think>` blocks, markdown fences, or fallback single JSON.
 */
function parseNdjsonMinutes(
  rawText: string,
  variables: string[]
): {
  speakers: { id: string; label: string; evidence: string }[];
  attendees: AttendeeRow[];
  actionItems: ActionItemRow[];
  fields: Record<string, string>;
} {
  // Strip reasoning blocks (e.g. Qwen3 <think>...</think>) and markdown fences
  const cleaned = rawText
    .replace(/<think>[\s\S]*?<\/think>/gi, "")
    .replace(/```(?:ndjson|jsonl|json)?\s*/gi, "")
    .replace(/```/g, "")
    .trim();

  const speakers: { id: string; label: string; evidence: string }[] = [];
  const attendees: AttendeeRow[] = [];
  const actionItems: ActionItemRow[] = [];
  const fields: Record<string, string> = {};
  for (const v of variables) {
    fields[v] = "";
  }

  const lines = cleaned
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  let parsedCount = 0;

  for (const line of lines) {
    if (!line.startsWith("{")) continue;
    let obj: Record<string, unknown>;
    try {
      obj = JSON.parse(line);
    } catch {
      // Try trimming trailing comma if LLM emitted array-like commas
      try {
        obj = JSON.parse(line.replace(/,\s*$/, ""));
      } catch {
        continue;
      }
    }

    const type = String(obj.type || "").toLowerCase();
    if (!type) continue;
    parsedCount++;

    if (type === "speaker") {
      speakers.push({
        id: String(obj.id || `speaker_${speakers.length + 1}`),
        label: String(obj.label || `Người nói ${speakers.length + 1}`),
        evidence: String(obj.evidence || "Phát biểu trong cuộc họp"),
      });
    } else if (type === "attendee") {
      attendees.push({
        stt: String(obj.stt || attendees.length + 1),
        name: String(obj.name || ""),
        roleAndDept: String(obj.roleAndDept || obj.role || ""),
        note: String(obj.note || ""),
      });
    } else if (type === "action") {
      actionItems.push({
        stt: String(obj.stt || actionItems.length + 1),
        department: String(obj.department || obj.owner || ""),
        taskContent: String(obj.taskContent || obj.task || obj.content || ""),
        deadline: String(obj.deadline || ""),
        note: String(obj.note || ""),
      });
    } else if (type === "meta" || type === "section") {
      const fieldKey = String(obj.field || obj.key || obj.id || "").trim();
      const val =
        typeof obj.value === "string"
          ? obj.value
          : typeof obj.content === "string"
          ? obj.content
          : obj.value != null
          ? JSON.stringify(obj.value)
          : "";
      if (fieldKey) {
        fields[fieldKey] = fields[fieldKey]
          ? `${fields[fieldKey]}\n\n${val}`
          : val;
      }
    }
  }

  // Fallback: if LLM returned a single monolithic JSON object instead of NDJSON
  if (parsedCount === 0) {
    try {
      const jsonStart = cleaned.indexOf("{");
      const jsonEnd = cleaned.lastIndexOf("}");
      if (jsonStart !== -1 && jsonEnd > jsonStart) {
        const parsed = JSON.parse(cleaned.slice(jsonStart, jsonEnd + 1));
        if (Array.isArray(parsed.speakers)) {
          parsed.speakers.forEach((s: Record<string, unknown>, i: number) =>
            speakers.push({
              id: String(s?.id || `speaker_${i + 1}`),
              label: String(s?.label || `Người nói ${i + 1}`),
              evidence: String(s?.evidence || "Phát biểu trong cuộc họp"),
            })
          );
        }
        if (Array.isArray(parsed.attendees)) {
          parsed.attendees.forEach((a: Record<string, unknown>, i: number) =>
            attendees.push({
              stt: String(a?.stt || i + 1),
              name: String(a?.name || ""),
              roleAndDept: String(a?.roleAndDept || ""),
              note: String(a?.note || ""),
            })
          );
        }
        if (Array.isArray(parsed.actionItems)) {
          parsed.actionItems.forEach((a: Record<string, unknown>, i: number) =>
            actionItems.push({
              stt: String(a?.stt || i + 1),
              department: String(a?.department || ""),
              taskContent: String(a?.taskContent || ""),
              deadline: String(a?.deadline || ""),
              note: String(a?.note || ""),
            })
          );
        }
        for (const v of variables) {
          const val = parsed[v] ?? parsed.fields?.[v];
          if (typeof val === "string") fields[v] = val;
        }
        parsedCount = 1;
      }
    } catch {
      // Fall through to error
    }
  }

  if (parsedCount === 0) {
    throw new Error(
      "Mô hình trả về dữ liệu không đúng định dạng NDJSON. Bấm Phân tích lại để tổng hợp từ bản gỡ băng đã lưu."
    );
  }

  return { speakers, attendees, actionItems, fields };
}

/**
 * Main Client-side Pipeline:
 * - hybrid: Groq Whisper (chunked Mono 16kHz MP3, max 2 parallel, retry + Gemini chunk fallback) -> Gemini v1beta NDJSON (15s timeout -> Groq LLM fallback)
 * - groq-only: Groq Whisper -> Groq LLM NDJSON
 * - gemini-only: Direct Gemini Files API upload -> Gemini v1beta NDJSON
 */
export async function analyzeAudioClient(
  params: AnalyzeClientParams
): Promise<AnalyzeClientResult> {
  const {
    mode,
    geminiModelId,
    groqModelId,
    detailLevel,
    outputLanguage,
    contextNotes,
    rawStructureSummary,
    audioFile,
    apiKeys,
    forceRetranscribe = false,
    onProgress,
  } = params;

  const variables =
    params.variables.length > 0
      ? params.variables
      : [
          "ten_cuoc_hop",
          "thoi_gian_dia_diem",
          "chu_toa",
          "thu_ky",
          "noi_dung_thao_luan",
          "y_kien_bo_phan",
          "ket_luan_chi_dao",
        ];

  const geminiKey = (apiKeys.gemini || "").trim();
  const groqKey = (apiKeys.groq || "").trim();
  const fallbackNotes: string[] = [];

  if (mode === "hybrid") {
    if (!groqKey) {
      throw new Error(
        "Chế độ Hybrid cần Groq API Key (gsk_...) để gỡ băng tốc độ cao. Mở Cài đặt API Keys để nhập."
      );
    }
    if (!geminiKey) {
      throw new Error(
        "Chế độ Hybrid cần Google Gemini API Key để tổng hợp biên bản. Mở Cài đặt API Keys để nhập."
      );
    }
  } else if (mode === "gemini-only") {
    if (!geminiKey) {
      throw new Error(
        "Chưa nhập Google Gemini API Key. Mở Cài đặt API Keys ở thanh Header để nhập."
      );
    }
  } else if (mode === "groq-only") {
    if (!groqKey) {
      throw new Error(
        "Chưa nhập Groq API Key (gsk_...). Mở Cài đặt API Keys ở thanh Header để nhập."
      );
    }
  }

  const systemInstruction = buildNdjsonSystemInstruction({
    detailLevel,
    outputLanguage,
    variables,
  });

  // =========================================================================
  // PATH A: GEMINI-ONLY DIRECT AUDIO (Gemini Files API -> Gemini v1beta NDJSON)
  // =========================================================================
  if (mode === "gemini-only") {
    const aiInstance = new GoogleGenAI({ apiKey: geminiKey });
    const mimeType = resolveAudioMimeType(audioFile.name, audioFile.type);
    let uploadedFileName: string | null = null;

    try {
      onProgress?.(
        1,
        20,
        `Đang tải "${audioFile.name}" lên Google Gemini Files API...`
      );

      const uploadedFile = await aiInstance.files.upload({
        file: audioFile,
        config: {
          mimeType,
          displayName: audioFile.name,
        },
      });

      uploadedFileName = uploadedFile.name || null;
      if (!uploadedFile.uri || !uploadedFileName) {
        throw new Error("Không nhận được URI file sau khi tải lên Gemini.");
      }

      onProgress?.(1, 75, "Đang chờ Google Cloud xác nhận file âm thanh...");

      let activeFile = uploadedFile;
      let pollCount = 0;
      while (activeFile.state === "PROCESSING" && pollCount < 450) {
        await sleep(2000);
        activeFile = await aiInstance.files.get({ name: uploadedFileName });
        pollCount++;
      }

      if (activeFile.state === "FAILED") {
        throw new Error("Google Gemini không xử lý được file âm thanh này.");
      }

      onProgress?.(
        2,
        55,
        `Đang nghe và tổng hợp song ngữ bằng ${geminiModelId} (chuẩn NDJSON)...`
      );

      const userPrompt = buildNdjsonUserPrompt({
        contextNotes,
        rawStructureSummary,
        variables,
      });

      const rawNdjson = await synthesizeWithGeminiV1Beta({
        apiKey: geminiKey,
        modelId: geminiModelId,
        systemInstruction,
        userPrompt,
        audioFileData: {
          fileUri: activeFile.uri!,
          mimeType: activeFile.mimeType || mimeType,
        },
        timeoutMs: 90_000, // Direct long audio on Gemini needs longer TTFT
      });

      onProgress?.(3, 95, "Đang ghép dữ liệu vào cấu trúc Word (.docx)...");
      const parsed = parseNdjsonMinutes(rawNdjson, variables);

      return {
        ...parsed,
        meta: {
          usedCachedTranscript: false,
          transcriptionEngine: `Gemini Direct Audio (${geminiModelId})`,
          synthesisEngine: geminiModelId,
          chunkCount: 1,
          fallbackNotes,
        },
      };
    } finally {
      if (uploadedFileName) {
        try {
          await aiInstance.files.delete({ name: uploadedFileName });
        } catch {
          // Ignore cleanup error
        }
      }
    }
  }

  // =========================================================================
  // PATH B: HYBRID & GROQ-ONLY (Step 1: Chunk + Groq Whisper + Cache -> Step 2: NDJSON)
  // =========================================================================
  const fingerprint = makeAudioFingerprint(audioFile);
  let mergedTranscript = "";
  let usedCachedTranscript = false;
  let chunkCount = 1;
  let transcriptionEngine = `Groq Whisper (${GROQ_WHISPER_MODEL})`;

  if (!forceRetranscribe) {
    const cached = await getCachedTranscript(fingerprint);
    if (cached && cached.transcript.trim().length > 0) {
      mergedTranscript = cached.transcript;
      usedCachedTranscript = true;
      chunkCount = cached.chunkCount || 1;
      transcriptionEngine = "Bản gỡ băng đã lưu (IndexedDB)";
      onProgress?.(
        1,
        100,
        `Đã tìm thấy bản gỡ băng lưu tạm (${chunkCount} đoạn), bỏ qua Bước 1...`
      );
    }
  }

  if (!mergedTranscript) {
    // Step 1A: Client-side Mono 16kHz MP3 chunking (<20MB per chunk, 12-15m, 10s overlap)
    const chunkResult = await chunkAndCompressAudio(audioFile, {
      onProgress: (pct, msg) => {
        onProgress?.(1, Math.round(pct * 0.35), msg);
      },
    });

    const { chunks, totalDurationSec } = chunkResult;
    chunkCount = chunks.length;

    // Step 1B: Controlled parallel Groq Whisper transcription (max 2 concurrent)
    const results: ChunkTranscript[] = new Array(chunks.length);
    const contextHint = contextNotes.trim().slice(0, 220);
    let nextQueueIdx = 0;
    let completedCount = 0;

    const worker = async () => {
      while (true) {
        const idx = nextQueueIdx++;
        if (idx >= chunks.length) break;

        const chunk = chunks[idx];
        const currentProgress = 35 + Math.round((completedCount / chunks.length) * 60);
        onProgress?.(
          1,
          currentProgress,
          `Đang gỡ băng đoạn ${idx + 1}/${chunks.length} (${formatTimestamp(
            chunk.startSec
          )} – ${formatTimestamp(chunk.endSec)})...`
        );

        try {
          results[idx] = await transcribeChunkWithGroq(
            chunk,
            groqKey,
            contextHint,
            (retryMsg) => onProgress?.(1, currentProgress, retryMsg)
          );
        } catch (groqErr) {
          if (geminiKey) {
            const note = `Đoạn ${idx + 1}/${chunks.length} chuyển sang Gemini nghe băng dự phòng.`;
            fallbackNotes.push(note);
            onProgress?.(1, currentProgress, note);
            results[idx] = await transcribeSingleChunkWithGeminiFallback(
              chunk,
              geminiKey,
              geminiModelId,
              contextNotes
            );
          } else {
            throw groqErr;
          }
        }

        completedCount++;
        const donePct = 35 + Math.round((completedCount / chunks.length) * 60);
        onProgress?.(
          1,
          donePct,
          `Đã gỡ băng xong ${completedCount}/${chunks.length} đoạn...`
        );
      }
    };

    const workerCount = Math.min(WHISPER_MAX_CONCURRENCY, chunks.length);
    await Promise.all(Array.from({ length: workerCount }, () => worker()));

    mergedTranscript = mergeChunkTranscripts(results);
    if (!mergedTranscript.trim()) {
      throw new Error("Không trích xuất được nội dung thoại từ file âm thanh.");
    }

    // Save raw transcript to IndexedDB silently for instant Step 2 retries / model switching
    await saveCachedTranscript({
      fingerprint,
      fileName: audioFile.name,
      fileSize: audioFile.size,
      totalDurationSec,
      chunkCount: chunks.length,
      transcript: mergedTranscript,
      engine: "groq-whisper",
      updatedAt: Date.now(),
    });
  }

  // =========================================================================
  // STEP 2: BILINGUAL NDJSON SYNTHESIS (Gemini v1beta + 15s Timeout -> Groq Fallback)
  // =========================================================================
  const userPrompt = buildNdjsonUserPrompt({
    contextNotes,
    rawStructureSummary,
    variables,
    transcript: mergedTranscript,
  });

  let rawNdjson = "";
  let synthesisEngine = "";

  if (mode === "hybrid") {
    onProgress?.(
      2,
      60,
      `Đang tổng hợp biên bản song ngữ bằng ${geminiModelId} (chuẩn NDJSON)...`
    );

    try {
      rawNdjson = await synthesizeWithGeminiV1Beta({
        apiKey: geminiKey,
        modelId: geminiModelId,
        systemInstruction,
        userPrompt,
        timeoutMs: GEMINI_FIRST_BYTE_TIMEOUT_MS,
      });
      synthesisEngine = geminiModelId;
    } catch (gemErr) {
      const errObj = gemErr as Error & { shouldFallback?: boolean };
      if (groqKey && (errObj.shouldFallback || true)) {
        const reason = errObj.message || "Gemini phản hồi chậm hoặc quá tải";
        const fbMsg = `Gemini gặp gián đoạn (${reason}). Tự chuyển sang Groq ${groqModelId} tổng hợp...`;
        fallbackNotes.push(fbMsg);
        onProgress?.(2, 72, fbMsg);

        const groqRes = await synthesizeWithGroqLlm({
          apiKey: groqKey,
          preferredModelId: groqModelId || "qwen/qwen3-32b",
          systemInstruction,
          userPrompt,
        });
        rawNdjson = groqRes.text;
        synthesisEngine = `${groqRes.usedModel} (Groq Fallback)`;
      } else {
        throw gemErr;
      }
    }
  } else {
    // groq-only
    onProgress?.(
      2,
      65,
      `Đang tổng hợp biên bản song ngữ bằng Groq ${groqModelId} (chuẩn NDJSON)...`
    );
    const groqRes = await synthesizeWithGroqLlm({
      apiKey: groqKey,
      preferredModelId: groqModelId || "qwen/qwen3-32b",
      systemInstruction,
      userPrompt,
    });
    rawNdjson = groqRes.text;
    synthesisEngine = groqRes.usedModel;
  }

  onProgress?.(3, 95, "Đang định dạng bảng biểu và đổ dữ liệu vào file Word (.docx)...");
  const parsed = parseNdjsonMinutes(rawNdjson, variables);

  return {
    ...parsed,
    meta: {
      usedCachedTranscript,
      transcriptionEngine,
      synthesisEngine,
      chunkCount,
      fallbackNotes,
    },
  };
}
