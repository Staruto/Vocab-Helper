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
  synthesize(request: TtsRequest, token: TtsSessionToken): Promise<TtsAudio>;
  cacheDescriptor?(request: TtsRequest): TtsCacheDescriptor;
}

export function isTtsSynthesisProvider(provider: unknown): provider is TtsSynthesisProvider {
  return typeof (provider as Partial<TtsSynthesisProvider> | null)?.synthesize === "function";
}
