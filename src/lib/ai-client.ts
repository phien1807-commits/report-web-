import { GoogleGenAI, Type, Schema } from "@google/genai";
import type { AttendeeRow, ActionItemRow } from "./docx-utils";

export type ProviderId = "gemini" | "openai" | "anthropic" | "openrouter";

export interface ModelOption {
  id: string;
  name: string;
  provider: ProviderId;
  description?: string;
}

export interface AnalyzeClientParams {
  provider: ProviderId;
  modelId: string;
  detailLevel: string;
  outputLanguage: string;
  contextNotes: string;
  rawStructureSummary: string;
  variables: string[];
  audioFile: File;
  apiKeys: Record<ProviderId, string>;
  onProgress?: (stage: 1 | 2 | 3, percent: number, text: string) => void;
}

export interface AnalyzeClientResult {
  speakers: { id: string; label: string; evidence: string }[];
  attendees: AttendeeRow[];
  actionItems: ActionItemRow[];
  fields: Record<string, string>;
}

function resolveAudioMimeType(fileName: string, browserMimeType?: string): string {
  const ext = "." + (fileName.split(".").pop()?.toLowerCase() || "");
  switch (ext) {
    case ".mp3":
      return "audio/mp3";
    case ".m4a":
      return "audio/mp4";
    case ".wav":
      return "audio/wav";
    case ".ogg":
      return "audio/ogg";
    case ".mp4":
      return "video/mp4";
    default:
      return browserMimeType || "audio/mp3";
  }
}

function getDetailLevelInstruction(detailLevel: string): string {
  switch (detailLevel) {
    case "concise":
      return `MỨC ĐỘ CHI TIẾT: "Tóm tắt ngắn gọn"
- Chỉ chắt lọc các ý chính đã thống nhất/chốt lại, các con số/số liệu sản xuất cốt lõi và danh sách đầu việc cần làm (Action Items kèm bộ phận phụ trách & thời hạn).
- Trình bày súc tích, cô đọng nhất có thể.`;
    case "detailed":
      return `MỨC ĐỘ CHI TIẾT: "Chi tiết"
- Giữ lại đầy đủ các lập luận, góc nhìn, nguyên nhân sự cố, lý do đồng ý hoặc phản đối của từng bộ phận/thành viên và toàn bộ diễn biến thảo luận theo trình tự mạch lạc.
- Tuyệt đối không ghi chép kiểu văn nói thô; phải biên tập lại toàn bộ sang văn phong hành chính doanh nghiệp/nhà máy chuẩn mực.`;
    case "standard":
    default:
      return `MỨC ĐỘ CHI TIẾT: "Tiêu chuẩn (Mặc định)"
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
  2. Các gạch đầu dòng nội dung trình bày THEO CẶP DÒNG: dòng trên là câu tiếng Việt hoàn chỉnh (bắt đầu bằng "- "), dòng ngay bên dưới là bản dịch tiếng Trung tương ứng (KHÔNG đánh dấu gạch đầu dòng lặp lại ở dòng tiếng Trung):
     Ví dụ:
     - Bộ phận Nhuộm báo cáo đã hoàn thành 95% sản lượng đơn hàng tháng 11, tỷ lệ hàng đạt chuẩn A đạt 98.5%.
       染整部报告已完成11月份订单产量的95%，A级品率达98.5%。
  3. Các cột và ô trong Bảng Thành phần tham dự (Chức vụ/Bộ phận, Ghi chú) và Bảng Công việc cần thực hiện (Bộ phận phụ trách, Nội dung thực hiện, Thời hạn, Ghi chú) ĐỀU trình bày song ngữ "Tiếng Việt / 中文" (hoặc dòng trên Tiếng Việt, dòng dưới Tiếng Trung).`;
  }
}

export async function fetchProviderModelsClient(
  provider: ProviderId,
  apiKey: string
): Promise<ModelOption[]> {
  const trimmedKey = apiKey.trim();

  if (provider === "gemini") {
    if (!trimmedKey) {
      throw new Error("Vui lòng nhập Gemini API Key trong 'Cài đặt API Keys' trước khi làm mới.");
    }
    const ai = new GoogleGenAI({ apiKey: trimmedKey });
    const pager = await ai.models.list();
    const fetchedModels: ModelOption[] = [];
    const seenIds = new Set<string>();

    for await (const model of pager) {
      const rawName = model.name || "";
      const id = rawName.replace(/^models\//, "");
      if (!id || seenIds.has(id)) continue;

      const lowerId = id.toLowerCase();
      if (!lowerId.includes("gemini")) continue;
      if (
        lowerId.includes("embedding") ||
        lowerId.includes("imagen") ||
        lowerId.includes("veo") ||
        lowerId.includes("aqa")
      ) {
        continue;
      }

      const actions: string[] =
        (model as unknown as { supportedActions?: string[] }).supportedActions ||
        (model as unknown as { supportedGenerationMethods?: string[] })
          .supportedGenerationMethods ||
        [];

      if (actions.length > 0 && !actions.includes("generateContent")) {
        continue;
      }

      seenIds.add(id);
      fetchedModels.push({
        id,
        name: model.displayName ? `${model.displayName} (${id})` : id,
        provider: "gemini",
        description: model.description || undefined,
      });
    }

    const defaultModelId = "gemini-flash-latest";
    const sortedModels = fetchedModels.sort((a, b) => {
      if (a.id === defaultModelId) return -1;
      if (b.id === defaultModelId) return 1;
      return b.id.localeCompare(a.id);
    });

    if (!seenIds.has(defaultModelId)) {
      sortedModels.unshift({
        id: defaultModelId,
        name: "Gemini Flash Latest (gemini-flash-latest - Mặc định)",
        provider: "gemini",
      });
    } else {
      const idx = sortedModels.findIndex((m) => m.id === defaultModelId);
      if (idx >= 0) {
        sortedModels[idx].name = "Gemini Flash Latest (gemini-flash-latest - Mặc định)";
      }
    }

    return sortedModels;
  }

  if (provider === "openai") {
    if (!trimmedKey) {
      throw new Error("Vui lòng nhập OpenAI API Key trong 'Cài đặt API Keys'.");
    }
    const res = await fetch("https://api.openai.com/v1/models", {
      headers: { Authorization: `Bearer ${trimmedKey}` },
    });
    if (!res.ok) {
      throw new Error(`OpenAI trả về mã lỗi ${res.status}`);
    }
    const data = await res.json();
    return (data.data || [])
      .map((m: { id: string }) => m.id)
      .filter((id: string) => /^(gpt-4o|gpt-4\.1|gpt-4\.5|o1|o3|o4)/i.test(id))
      .sort()
      .reverse()
      .map((id: string) => ({
        id,
        name: id,
        provider: "openai" as const,
      }));
  }

  if (provider === "anthropic") {
    if (!trimmedKey) {
      throw new Error("Vui lòng nhập Anthropic API Key trong 'Cài đặt API Keys'.");
    }
    const res = await fetch("https://api.anthropic.com/v1/models", {
      headers: {
        "x-api-key": trimmedKey,
        "anthropic-version": "2023-06-01",
        "anthropic-dangerous-direct-browser-access": "true",
      },
    });
    if (!res.ok) {
      throw new Error(`Anthropic trả về mã lỗi ${res.status}`);
    }
    const data = await res.json();
    return (data.data || []).map((m: { id: string; display_name?: string }) => ({
      id: m.id,
      name: m.display_name ? `${m.display_name} (${m.id})` : m.id,
      provider: "anthropic" as const,
    }));
  }

  if (provider === "openrouter") {
    const res = await fetch("https://openrouter.ai/api/v1/models");
    if (!res.ok) {
      throw new Error(`OpenRouter trả về mã lỗi ${res.status}`);
    }
    const data = await res.json();
    return (data.data || []).slice(0, 80).map((m: { id: string; name?: string }) => ({
      id: m.id,
      name: m.name ? `${m.name} (${m.id})` : m.id,
      provider: "openrouter" as const,
    }));
  }

  throw new Error("Nhà cung cấp AI không hợp lệ.");
}

async function generateJsonWithExternalProviderClient(params: {
  provider: ProviderId;
  modelId: string;
  apiKey: string;
  systemInstruction: string;
  userPrompt: string;
}): Promise<string> {
  const { provider, modelId, apiKey, systemInstruction, userPrompt } = params;

  if (provider === "openai" || provider === "openrouter") {
    const endpoint =
      provider === "openai"
        ? "https://api.openai.com/v1/chat/completions"
        : "https://openrouter.ai/api/v1/chat/completions";

    const res = await fetch(endpoint, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Authorization: `Bearer ${apiKey}`,
      },
      body: JSON.stringify({
        model: modelId,
        response_format: { type: "json_object" },
        messages: [
          { role: "system", content: systemInstruction },
          { role: "user", content: userPrompt },
        ],
        temperature: 0.2,
      }),
    });

    const data = await res.json();
    if (!res.ok) {
      throw new Error(
        data?.error?.message || `Lỗi khi gọi ${provider.toUpperCase()} (${res.status})`
      );
    }
    return data.choices?.[0]?.message?.content || "{}";
  }

  if (provider === "anthropic") {
    const res = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-api-key": apiKey,
        "anthropic-version": "2023-06-01",
        "anthropic-dangerous-direct-browser-access": "true",
      },
      body: JSON.stringify({
        model: modelId,
        max_tokens: 8192,
        system: systemInstruction,
        messages: [
          {
            role: "user",
            content: `${userPrompt}\n\nCHÚ Ý QUAN TRỌNG: Chỉ trả về duy nhất 01 JSON object hợp lệ, không kèm văn bản giải thích bên ngoài.`,
          },
        ],
        temperature: 0.2,
      }),
    });

    const data = await res.json();
    if (!res.ok) {
      throw new Error(
        data?.error?.message || `Lỗi khi gọi Anthropic Claude (${res.status})`
      );
    }
    const textBlock = (data.content || []).find(
      (b: { type: string; text?: string }) => b.type === "text"
    );
    return textBlock?.text || "{}";
  }

  throw new Error(`Provider không được hỗ trợ: ${provider}`);
}

export async function analyzeAudioClient(
  params: AnalyzeClientParams
): Promise<AnalyzeClientResult> {
  const {
    provider,
    modelId,
    detailLevel,
    outputLanguage,
    contextNotes,
    rawStructureSummary,
    audioFile,
    apiKeys,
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
  const openaiKey = (apiKeys.openai || "").trim();
  const anthropicKey = (apiKeys.anthropic || "").trim();
  const openrouterKey = (apiKeys.openrouter || "").trim();

  const mimeType = resolveAudioMimeType(audioFile.name, audioFile.type);
  const detailInstruction = getDetailLevelInstruction(detailLevel);
  const languageInstruction = getLanguageInstruction(outputLanguage);

  const systemInstruction = `Bạn là một Thư ký cuộc họp cao cấp, chuyên gia biên phiên dịch Việt - Trung (越中高级会议秘书与同声传译专家) làm việc tại các Tập đoàn, Văn phòng và Nhà máy sản xuất (dệt nhuộm, may mặc, điện tử, cơ khí, xuất nhập khẩu).

NHIỆM VỤ CỦA BẠN:
Phân tích toàn bộ nội dung cuộc họp từ băng ghi âm (hoặc bản gỡ băng), kết hợp với "Ngữ cảnh nhân sự & Ghi chú bổ sung" và "Cấu trúc biểu mẫu Word (.docx) của công ty" để tạo dữ liệu biên bản họp hoàn chỉnh.

NGUYÊN TẮC XỬ LÝ BẮT BUỘC:
1. LỌC NHIỄU & BIÊN TẬP CHUYÊN NGHIỆP:
   - Loại bỏ hoàn toàn tiếng ậm ừ, câu nói lặp lại, tiếng ồn xưởng/văn phòng và chuyện phiếm ngoài lề.
   - Chuyển đổi ngôn ngữ nói sang văn phong biên bản hành chính doanh nghiệp chuẩn mực, rõ ràng, có đánh số thứ tự và gạch đầu dòng mạch lạc.
   - ${detailInstruction}

2. QUY TẮC NGÔN NGỮ & TRÌNH BÀY SONG NGỮ VIỆT - TRUNG:
   - ${languageInstruction}

3. NHẬN DIỆN VAI TRÒ NGƯỜI NÓI & TRÍCH XUẤT BẢNG BIỂU TỰ ĐỘNG:
   - Phân biệt chính xác Chủ tọa / Người chủ trì (主持人), Thư ký (记录人) và các Trưởng bộ phận / Thành viên phát biểu.
   - Sử dụng nhất quán tên/nhãn trong trường "label" của mảng "speakers" xuyên suốt toàn bộ nội dung biên bản để hỗ trợ tính năng đổi tên hàng loạt.
   - Tự động lập danh sách cho 2 bảng quan trọng:
     + "attendees" (Bảng Thành phần tham dự): Gồm STT ("stt"), Họ và tên ("name"), Chức vụ & Bộ phận ("roleAndDept"), Ghi chú vai trò ("note").
     + "actionItems" (Bảng Công việc cần thực hiện): Gồm STT ("stt"), Bộ phận/Người phụ trách ("department"), Nội dung công việc chi tiết ("taskContent"), Thời hạn hoàn thành ("deadline"), Ghi chú ("note").

4. CẤU TRÚC JSON ĐẦU RA NGHIÊM NGẶT:
   - Trả về duy nhất 01 đối tượng JSON hợp lệ bao gồm:
     + "speakers": [{ "id": "speaker_1", "label": "...", "evidence": "..." }]
     + "attendees": [{ "stt": "1", "name": "...", "roleAndDept": "...", "note": "..." }]
     + "actionItems": [{ "stt": "1", "department": "...", "taskContent": "...", "deadline": "...", "note": "..." }]
     + Đầy đủ 100% các trường khóa văn bản sau: ${JSON.stringify(variables)}.`;

  const userPrompt = `Hãy phân tích cuộc họp và trả về JSON biên bản họp theo đúng cấu trúc yêu cầu.

THÔNG TIN NGỮ CẢNH NHÂN SỰ & GHI CHÚ BỔ SUNG:
${contextNotes || "(Không có ghi chú bổ sung - hãy tự nhận diện từ nội dung âm thanh)"}

CẤU TRÚC FILE BIÊN BẢN MẪU (.DOCX) CỦA CÔNG TY:
${rawStructureSummary || "Mẫu biên bản họp công ty tiêu chuẩn."}

DANH SÁCH CÁC TRƯỜNG NỘI DUNG CẦN ĐIỀN:
${variables.map((v, idx) => `${idx + 1}. "${v}"`).join("\n")}

YÊU CẦU KẾT QUẢ JSON:
Trả về JSON object gồm:
- "speakers": Danh sách người nói [{ "id", "label", "evidence" }]
- "attendees": Danh sách thành viên dự họp [{ "stt", "name", "roleAndDept", "note" }]
- "actionItems": Danh sách công việc cần thực hiện [{ "stt", "department", "taskContent", "deadline", "note" }]
- Và toàn bộ các khóa: ${variables.map((v) => `"${v}"`).join(", ")}.`;

  const schemaProperties: Record<string, Schema> = {
    speakers: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          id: { type: Type.STRING },
          label: { type: Type.STRING },
          evidence: { type: Type.STRING },
        },
        required: ["id", "label", "evidence"],
      },
    },
    attendees: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          stt: { type: Type.STRING },
          name: { type: Type.STRING },
          roleAndDept: { type: Type.STRING },
          note: { type: Type.STRING },
        },
        required: ["stt", "name", "roleAndDept", "note"],
      },
    },
    actionItems: {
      type: Type.ARRAY,
      items: {
        type: Type.OBJECT,
        properties: {
          stt: { type: Type.STRING },
          department: { type: Type.STRING },
          taskContent: { type: Type.STRING },
          deadline: { type: Type.STRING },
          note: { type: Type.STRING },
        },
        required: ["stt", "department", "taskContent", "deadline", "note"],
      },
    },
  };

  for (const variableName of variables) {
    if (["speakers", "attendees", "actionItems"].includes(variableName)) continue;
    schemaProperties[variableName] = {
      type: Type.STRING,
      description: `Nội dung điền vào mục ${variableName}`,
    };
  }

  const requiredKeys = Array.from(
    new Set(["speakers", "attendees", "actionItems", ...variables])
  );

  let aiInstance: GoogleGenAI | null = null;
  let uploadedFileName: string | null = null;
  let rawJsonText = "{}";

  try {
    if (provider === "gemini") {
      if (!geminiKey) {
        throw new Error(
          "Chưa có Gemini API Key. Vui lòng bấm nút 'Cài đặt API Keys' ở góc phải thanh Header để nhập API Key của bạn."
        );
      }

      aiInstance = new GoogleGenAI({ apiKey: geminiKey });

      onProgress?.(
        1,
        25,
        `Giai đoạn 1/3: Đang tải trực tiếp file "${audioFile.name}" lên Google Gemini Files API...`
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
        throw new Error("Không nhận được URI file sau khi tải lên Gemini Files API.");
      }

      onProgress?.(
        1,
        80,
        "Giai đoạn 1/3: Đang xác nhận trạng thái file âm thanh trên Google Cloud..."
      );

      let activeFile = uploadedFile;
      let pollCount = 0;
      while (activeFile.state === "PROCESSING" && pollCount < 450) {
        await new Promise((resolve) => setTimeout(resolve, 2000));
        activeFile = await aiInstance.files.get({ name: uploadedFileName });
        pollCount++;
      }

      if (activeFile.state === "FAILED") {
        throw new Error("Google Gemini không thể xử lý file âm thanh này (state: FAILED).");
      }

      onProgress?.(
        2,
        60,
        `Giai đoạn 2/3: Model ${modelId} đang nghe & phân tích nội dung, nhận diện người nói và biên dịch...`
      );

      const response = await aiInstance.models.generateContent({
        model: modelId,
        contents: [
          {
            role: "user",
            parts: [
              {
                fileData: {
                  fileUri: activeFile.uri!,
                  mimeType: activeFile.mimeType || mimeType,
                },
              },
              { text: userPrompt },
            ],
          },
        ],
        config: {
          systemInstruction,
          responseMimeType: "application/json",
          responseSchema: {
            type: Type.OBJECT,
            properties: schemaProperties,
            required: requiredKeys,
          },
          temperature: 0.2,
        },
      });

      rawJsonText = response.text || "{}";
    } else {
      const targetApiKey =
        provider === "openai"
          ? openaiKey
          : provider === "anthropic"
          ? anthropicKey
          : openrouterKey;

      if (!targetApiKey) {
        throw new Error(
          `Chưa có API Key cho ${provider.toUpperCase()}. Vui lòng bấm 'Cài đặt API Keys' ở thanh Header.`
        );
      }

      let audioTranscript = "";

      if (geminiKey) {
        aiInstance = new GoogleGenAI({ apiKey: geminiKey });

        onProgress?.(
          1,
          30,
          `Giai đoạn 1/3: Đang tải "${audioFile.name}" lên Gemini Files API để gỡ băng âm thanh...`
        );

        const uploadedFile = await aiInstance.files.upload({
          file: audioFile,
          config: { mimeType, displayName: audioFile.name },
        });
        uploadedFileName = uploadedFile.name || null;

        let activeFile = uploadedFile;
        let pollCount = 0;
        while (activeFile.state === "PROCESSING" && pollCount < 450 && uploadedFileName) {
          await new Promise((resolve) => setTimeout(resolve, 2000));
          activeFile = await aiInstance.files.get({ name: uploadedFileName });
          pollCount++;
        }

        onProgress?.(
          2,
          50,
          "Giai đoạn 2/3: Đang trích xuất văn bản & phân biệt người nói từ file ghi âm..."
        );

        const transRes = await aiInstance.models.generateContent({
          model: "gemini-flash-latest",
          contents: [
            {
              role: "user",
              parts: [
                {
                  fileData: {
                    fileUri: activeFile.uri!,
                    mimeType: activeFile.mimeType || mimeType,
                  },
                },
                {
                  text: `Hãy nghe toàn bộ file ghi âm cuộc họp này và gỡ băng chi tiết kèm phân biệt người nói (Speaker Diarization). Ngữ cảnh nhân sự: ${contextNotes || "Tự nhận diện"}.`,
                },
              ],
            },
          ],
        });
        audioTranscript = transRes.text || "";
      } else if (openaiKey) {
        onProgress?.(
          1,
          40,
          "Giai đoạn 1/3: Đang gửi file âm thanh tới OpenAI Whisper..."
        );
        const whisperForm = new FormData();
        whisperForm.append("file", audioFile, audioFile.name);
        whisperForm.append("model", "whisper-1");

        const whisperRes = await fetch("https://api.openai.com/v1/audio/transcriptions", {
          method: "POST",
          headers: { Authorization: `Bearer ${openaiKey}` },
          body: whisperForm,
        });
        const whisperData = await whisperRes.json();
        if (!whisperRes.ok) {
          throw new Error(
            whisperData?.error?.message ||
              "Không thể gỡ băng bằng OpenAI Whisper. (Với file trên 25MB, vui lòng nhập thêm Gemini API Key)."
          );
        }
        audioTranscript = whisperData.text || "";
      } else {
        throw new Error(
          "Để sử dụng OpenAI/Claude/OpenRouter với file âm thanh, vui lòng nhập thêm Gemini API Key (hoặc OpenAI Key) trong 'Cài đặt API Keys' để thực hiện bước gỡ băng âm thanh."
        );
      }

      onProgress?.(
        2,
        75,
        `Giai đoạn 2/3: Model ${modelId} (${provider.toUpperCase()}) đang biên tập biên bản...`
      );

      rawJsonText = await generateJsonWithExternalProviderClient({
        provider,
        modelId,
        apiKey: targetApiKey,
        systemInstruction,
        userPrompt: `${userPrompt}\n\nBẢN GỠ BĂNG ÂM THANH CUỘC HỌP:\n${audioTranscript}`,
      });
    }

    onProgress?.(
      3,
      95,
      "Giai đoạn 3/3: Đang định dạng cấu trúc bảng biểu & điền dữ liệu vào mẫu Word (.docx)..."
    );

    let parsedJson: Record<string, unknown>;
    try {
      const cleaned = rawJsonText
        .replace(/^```json\s*/i, "")
        .replace(/^```\s*/i, "")
        .replace(/\s*```$/, "")
        .trim();
      parsedJson = JSON.parse(cleaned);
    } catch (parseErr) {
      console.error("Failed to parse AI JSON output:", rawJsonText, parseErr);
      throw new Error("AI trả về dữ liệu không đúng định dạng JSON. Vui lòng thử lại.");
    }

    const speakers = Array.isArray(parsedJson.speakers)
      ? parsedJson.speakers.map((s: Record<string, unknown>, idx: number) => ({
          id: String(s?.id || `speaker_${idx + 1}`),
          label: String(s?.label || `Người nói ${idx + 1}`),
          evidence: String(s?.evidence || "Phát biểu trong cuộc họp"),
        }))
      : [];

    const attendees: AttendeeRow[] = Array.isArray(parsedJson.attendees)
      ? parsedJson.attendees.map((a: Record<string, unknown>, idx: number) => ({
          stt: String(a?.stt || idx + 1),
          name: String(a?.name || ""),
          roleAndDept: String(a?.roleAndDept || ""),
          note: String(a?.note || ""),
        }))
      : [];

    const actionItems: ActionItemRow[] = Array.isArray(parsedJson.actionItems)
      ? parsedJson.actionItems.map((item: Record<string, unknown>, idx: number) => ({
          stt: String(item?.stt || idx + 1),
          department: String(item?.department || ""),
          taskContent: String(item?.taskContent || ""),
          deadline: String(item?.deadline || ""),
          note: String(item?.note || ""),
        }))
      : [];

    const outFields: Record<string, string> = {};
    const nestedFields =
      parsedJson.fields && typeof parsedJson.fields === "object"
        ? (parsedJson.fields as Record<string, unknown>)
        : {};

    for (const varName of variables) {
      const rawVal =
        parsedJson[varName] !== undefined ? parsedJson[varName] : nestedFields[varName];
      if (rawVal === undefined || rawVal === null) {
        outFields[varName] = "";
      } else if (typeof rawVal === "string") {
        outFields[varName] = rawVal;
      } else {
        outFields[varName] = JSON.stringify(rawVal, null, 2);
      }
    }

    return {
      speakers,
      attendees,
      actionItems,
      fields: outFields,
    };
  } finally {
    if (aiInstance && uploadedFileName) {
      try {
        await aiInstance.files.delete({ name: uploadedFileName });
      } catch {
        // Ignore cleanup error
      }
    }
  }
}
