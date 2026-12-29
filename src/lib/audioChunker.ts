import { Mp3Encoder } from "@breezystack/lamejs";

export interface AudioChunk {
  index: number;
  total: number;
  startSec: number;
  endSec: number;
  overlapSec: number;
  blob: Blob;
  fileName: string;
  mimeType: string;
  sizeBytes: number;
}

export interface ChunkAudioOptions {
  /** Target duration per chunk in seconds (default: 840s = 14 minutes, within 12–15 min). */
  chunkDurationSec?: number;
  /** Overlap duration between consecutive chunks in seconds (default: 10s). */
  overlapSec?: number;
  /** Target sample rate in Hz (default: 16000Hz for Whisper). */
  targetSampleRate?: number;
  /** Target MP3 bitrate in kbps (default: 48kbps -> ~5MB per 14-min mono chunk). */
  bitrateKbps?: number;
  /** Strict maximum chunk size in bytes (default: 20MB, safely below Groq's 25MB limit). */
  maxChunkBytes?: number;
  /** Optional progress callback during decoding and chunk compression. */
  onProgress?: (percent: number, message: string) => void;
}

export interface ChunkAudioResult {
  chunks: AudioChunk[];
  totalDurationSec: number;
  sampleRate: number;
}

const DEFAULT_CHUNK_DURATION_SEC = 14 * 60; // 14 minutes (within 12-15 min)
const DEFAULT_OVERLAP_SEC = 10;
const DEFAULT_SAMPLE_RATE = 16000;
const DEFAULT_BITRATE_KBPS = 48;
const MAX_SAFE_CHUNK_BYTES = 20 * 1024 * 1024; // 20 MB

export function formatTimestamp(totalSeconds: number): string {
  const safe = Math.max(0, Math.floor(totalSeconds));
  const mins = Math.floor(safe / 60);
  const secs = safe % 60;
  return `${String(mins).padStart(2, "0")}:${String(secs).padStart(2, "0")}`;
}

function yieldToMainThread(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

function float32ToInt16(float32: Float32Array): Int16Array {
  const int16 = new Int16Array(float32.length);
  for (let i = 0; i < float32.length; i++) {
    const s = Math.max(-1, Math.min(1, float32[i]));
    int16[i] = s < 0 ? Math.round(s * 0x8000) : Math.round(s * 0x7fff);
  }
  return int16;
}

async function encodeMonoPcmToMp3(
  pcmFloat32: Float32Array,
  sampleRate: number,
  kbps: number
): Promise<Blob> {
  const int16 = float32ToInt16(pcmFloat32);
  const encoder = new Mp3Encoder(1, sampleRate, kbps);
  const blockSize = 1152;
  const mp3Parts: BlobPart[] = [];

  for (let i = 0; i < int16.length; i += blockSize) {
    const slice = int16.subarray(i, Math.min(i + blockSize, int16.length));
    const encoded = encoder.encodeBuffer(slice);
    if (encoded.length > 0) {
      mp3Parts.push(new Uint8Array(encoded));
    }
    // Yield periodically every ~250 blocks (~18 seconds of 16kHz audio) so UI stays responsive
    if ((i / blockSize) % 250 === 0) {
      await yieldToMainThread();
    }
  }

  const flushed = encoder.flush();
  if (flushed.length > 0) {
    mp3Parts.push(new Uint8Array(flushed));
  }

  return new Blob(mp3Parts, { type: "audio/mpeg" });
}

async function resampleChunkToMono16k(
  sourceBuffer: AudioBuffer,
  startSec: number,
  durationSec: number,
  targetSampleRate: number
): Promise<Float32Array> {
  const targetFrameCount = Math.max(1, Math.ceil(durationSec * targetSampleRate));
  const OfflineCtx =
    window.OfflineAudioContext ||
    (window as unknown as { webkitOfflineAudioContext: typeof OfflineAudioContext })
      .webkitOfflineAudioContext;

  if (!OfflineCtx) {
    throw new Error("Trình duyệt không hỗ trợ OfflineAudioContext để nén âm thanh.");
  }

  const offlineCtx = new OfflineCtx(1, targetFrameCount, targetSampleRate);
  const source = offlineCtx.createBufferSource();
  source.buffer = sourceBuffer;
  source.connect(offlineCtx.destination);
  source.start(0, startSec, durationSec);

  const rendered = await offlineCtx.startRendering();
  return rendered.getChannelData(0);
}

/**
 * Splits and compresses any browser-decodable audio/video file (.mp3, .m4a, .wav, .ogg, .mp4)
 * into Mono 16kHz MP3 chunks of 12–15 minutes with 10s overlap, guaranteed < 20MB per chunk.
 */
export async function chunkAndCompressAudio(
  file: File,
  options: ChunkAudioOptions = {}
): Promise<ChunkAudioResult> {
  const chunkDurationSec = options.chunkDurationSec ?? DEFAULT_CHUNK_DURATION_SEC;
  const overlapSec = options.overlapSec ?? DEFAULT_OVERLAP_SEC;
  const targetSampleRate = options.targetSampleRate ?? DEFAULT_SAMPLE_RATE;
  const bitrateKbps = options.bitrateKbps ?? DEFAULT_BITRATE_KBPS;
  const maxChunkBytes = options.maxChunkBytes ?? MAX_SAFE_CHUNK_BYTES;
  const onProgress = options.onProgress;

  onProgress?.(4, `Đang đọc file "${file.name}" vào bộ nhớ trình duyệt...`);
  const arrayBuffer = await file.arrayBuffer();

  const AudioCtx =
    window.AudioContext ||
    (window as unknown as { webkitAudioContext: typeof AudioContext }).webkitAudioContext;

  if (!AudioCtx) {
    if (file.size <= maxChunkBytes) {
      return {
        chunks: [
          {
            index: 0,
            total: 1,
            startSec: 0,
            endSec: 0,
            overlapSec: 0,
            blob: file,
            fileName: file.name,
            mimeType: file.type || "audio/mpeg",
            sizeBytes: file.size,
          },
        ],
        totalDurationSec: 0,
        sampleRate: targetSampleRate,
      };
    }
    throw new Error("Trình duyệt không hỗ trợ Web Audio API để cắt file lớn.");
  }

  onProgress?.(10, "Đang giải mã sóng âm (Web Audio API)...");
  const audioCtx = new AudioCtx();
  let decodedBuffer: AudioBuffer;

  try {
    decodedBuffer = await audioCtx.decodeAudioData(arrayBuffer.slice(0));
  } catch (decodeErr) {
    // Fallback if browser cannot decode exotic container but file is already under 20MB
    if (file.size <= maxChunkBytes) {
      return {
        chunks: [
          {
            index: 0,
            total: 1,
            startSec: 0,
            endSec: 0,
            overlapSec: 0,
            blob: file,
            fileName: file.name,
            mimeType: file.type || "audio/mpeg",
            sizeBytes: file.size,
          },
        ],
        totalDurationSec: 0,
        sampleRate: targetSampleRate,
      };
    }
    throw new Error(
      `Không thể giải mã file âm thanh trên trình duyệt (${
        decodeErr instanceof Error ? decodeErr.message : "lỗi codec"
      }). Hãy thử chuyển sang .mp3 hoặc dùng chế độ Chỉ Google Gemini.`
    );
  } finally {
    try {
      await audioCtx.close();
    } catch {
      // Ignore close error
    }
  }

  const totalDurationSec = decodedBuffer.duration;
  const ranges: { startSec: number; endSec: number; overlapSec: number }[] = [];

  if (totalDurationSec <= chunkDurationSec + 30) {
    ranges.push({ startSec: 0, endSec: totalDurationSec, overlapSec: 0 });
  } else {
    const stepSec = Math.max(60, chunkDurationSec - overlapSec);
    let cursor = 0;
    while (cursor < totalDurationSec) {
      const end = Math.min(totalDurationSec, cursor + chunkDurationSec);
      ranges.push({
        startSec: cursor,
        endSec: end,
        overlapSec: cursor === 0 ? 0 : overlapSec,
      });
      if (end >= totalDurationSec) break;
      cursor += stepSec;
    }
  }

  const chunks: AudioChunk[] = [];
  const total = ranges.length;
  const baseName = file.name.replace(/\.[^.]+$/, "");

  for (let i = 0; i < total; i++) {
    const range = ranges[i];
    const duration = Math.max(0.5, range.endSec - range.startSec);
    const pct = 15 + Math.round(((i + 0.5) / total) * 80);

    onProgress?.(
      pct,
      `Đang nén Mono 16kHz đoạn ${i + 1}/${total} (${formatTimestamp(range.startSec)} – ${formatTimestamp(range.endSec)})...`
    );

    const monoPcm = await resampleChunkToMono16k(
      decodedBuffer,
      range.startSec,
      duration,
      targetSampleRate
    );

    let mp3Blob = await encodeMonoPcmToMp3(monoPcm, targetSampleRate, bitrateKbps);

    // Guarantee < 20MB safety margin (re-encode at lower bitrate if ever needed)
    if (mp3Blob.size > maxChunkBytes) {
      mp3Blob = await encodeMonoPcmToMp3(monoPcm, targetSampleRate, 24);
    }
    if (mp3Blob.size > maxChunkBytes) {
      mp3Blob = await encodeMonoPcmToMp3(monoPcm, targetSampleRate, 16);
    }

    chunks.push({
      index: i,
      total,
      startSec: range.startSec,
      endSec: range.endSec,
      overlapSec: range.overlapSec,
      blob: mp3Blob,
      fileName: `${baseName}_part${String(i + 1).padStart(2, "0")}.mp3`,
      mimeType: "audio/mpeg",
      sizeBytes: mp3Blob.size,
    });
  }

  onProgress?.(100, `Đã chuẩn bị ${total} đoạn âm thanh Mono 16kHz (dưới 20MB/đoạn).`);

  return {
    chunks,
    totalDurationSec,
    sampleRate: targetSampleRate,
  };
}
