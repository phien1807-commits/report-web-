export interface CachedTranscriptEntry {
  fingerprint: string;
  fileName: string;
  fileSize: number;
  totalDurationSec: number;
  chunkCount: number;
  transcript: string;
  engine: "groq-whisper" | "gemini-audio";
  updatedAt: number;
}

const DB_NAME = "SmartMinutesTranscriptCache";
const DB_VERSION = 1;
const STORE_NAME = "transcripts";
const LOCAL_FALLBACK_PREFIX = "smart_minutes_transcript_cache_";
const MAX_CACHED_ENTRIES = 12;

export function makeAudioFingerprint(file: File): string {
  return `${file.name}::${file.size}::${file.lastModified}`;
}

function openCacheDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof window === "undefined" || !("indexedDB" in window)) {
      reject(new Error("IndexedDB unavailable"));
      return;
    }

    const request = window.indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        const store = db.createObjectStore(STORE_NAME, { keyPath: "fingerprint" });
        store.createIndex("updatedAt", "updatedAt", { unique: false });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error("Failed to open IndexedDB"));
  });
}

export async function getCachedTranscript(
  fingerprint: string
): Promise<CachedTranscriptEntry | null> {
  try {
    const db = await openCacheDb();
    return await new Promise<CachedTranscriptEntry | null>((resolve) => {
      const tx = db.transaction(STORE_NAME, "readonly");
      const store = tx.objectStore(STORE_NAME);
      const req = store.get(fingerprint);
      req.onsuccess = () => {
        db.close();
        resolve((req.result as CachedTranscriptEntry | undefined) ?? null);
      };
      req.onerror = () => {
        db.close();
        resolve(null);
      };
    });
  } catch {
    // Fallback to localStorage for restricted browser contexts
    try {
      const raw = localStorage.getItem(LOCAL_FALLBACK_PREFIX + fingerprint);
      return raw ? (JSON.parse(raw) as CachedTranscriptEntry) : null;
    } catch {
      return null;
    }
  }
}

export async function saveCachedTranscript(
  entry: CachedTranscriptEntry
): Promise<void> {
  try {
    const db = await openCacheDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, "readwrite");
      const store = tx.objectStore(STORE_NAME);
      store.put(entry);

      // Prune oldest entries if exceeding MAX_CACHED_ENTRIES
      const allReq = store.getAll();
      allReq.onsuccess = () => {
        const all = (allReq.result as CachedTranscriptEntry[]) || [];
        if (all.length > MAX_CACHED_ENTRIES) {
          all
            .sort((a, b) => b.updatedAt - a.updatedAt)
            .slice(MAX_CACHED_ENTRIES)
            .forEach((oldItem) => store.delete(oldItem.fingerprint));
        }
      };

      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => {
        db.close();
        reject(tx.error);
      };
    });
  } catch {
    // Fallback to localStorage (only if transcript fits comfortably)
    try {
      if (entry.transcript.length < 300_000) {
        localStorage.setItem(
          LOCAL_FALLBACK_PREFIX + entry.fingerprint,
          JSON.stringify(entry)
        );
      }
    } catch {
      // Ignore quota errors
    }
  }
}

export async function clearCachedTranscript(fingerprint: string): Promise<void> {
  try {
    const db = await openCacheDb();
    await new Promise<void>((resolve) => {
      const tx = db.transaction(STORE_NAME, "readwrite");
      tx.objectStore(STORE_NAME).delete(fingerprint);
      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => {
        db.close();
        resolve();
      };
    });
  } catch {
    // Ignore
  }
  try {
    localStorage.removeItem(LOCAL_FALLBACK_PREFIX + fingerprint);
  } catch {
    // Ignore
  }
}
