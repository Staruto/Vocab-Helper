import type { TtsRequest, TtsSessionToken } from "./tts.js";

/** Audio returned by a synthesis provider and consumed by the cache/player. */
export type TtsAudio = {
  data: Uint8Array;
  format: string;
  mimeType?: string;
};

/** Optional values that distinguish one provider's generated audio. */
export type TtsCacheDescriptor = {
  voice?: string;
  model?: string;
  format?: string;
};

/** A provider that generates audio instead of playing it itself. */
export interface TtsSynthesisProvider {
  readonly cacheAudio?: boolean;
  synthesize(request: TtsRequest, token: TtsSessionToken): Promise<TtsAudio>;
  cacheDescriptor?(request: TtsRequest): TtsCacheDescriptor;
}

export function isTtsSynthesisProvider(provider: unknown): provider is TtsSynthesisProvider {
  return typeof (provider as Partial<TtsSynthesisProvider> | null)?.synthesize === "function";
}

export function isTtsWave(data: Uint8Array): boolean {
  const bytes = Buffer.from(data.buffer, data.byteOffset, data.byteLength);
  if (bytes.length < 12 || bytes.toString("ascii", 0, 4) !== "RIFF" || bytes.toString("ascii", 8, 12) !== "WAVE") return false;
  const end = bytes.readUInt32LE(4) + 8;
  if (end > bytes.length) return false;
  let hasFormat = false;
  let hasAudio = false;
  for (let offset = 12; offset + 8 <= end;) {
    const size = bytes.readUInt32LE(offset + 4);
    if (offset + 8 + size > end) return false;
    const chunk = bytes.toString("ascii", offset, offset + 4);
    if (chunk === "fmt " && size >= 16) hasFormat = true;
    if (chunk === "data" && size > 0) hasAudio = true;
    offset += 8 + size + size % 2;
  }
  return hasFormat && hasAudio;
}
