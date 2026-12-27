import { createHash } from "node:crypto";
import { mkdir, readdir, readFile, rename, rm, stat, writeFile } from "node:fs/promises";
import { homedir } from "node:os";
import { join } from "node:path";
import type { TtsAudio, TtsCacheDescriptor } from "./tts-audio.js";
import type { TtsSessionToken } from "./tts.js";

export type TtsCacheKey = {
  provider: string;
  voice?: string;
  model?: string;
  languageCode: string;
  text: string;
  format: string;
};

export type TtsCacheOptions = {
  /** Override the OS cache directory, primarily useful for tests. */
  directory?: string;
  rootDir?: string;
  maxBytes?: number;
  maxAgeMs?: number;
  now?: () => number;
};

const DEFAULT_MAX_BYTES = 64 * 1024 * 1024;
const DEFAULT_MAX_AGE_MS = 30 * 24 * 60 * 60 * 1000;

export function normalizeTtsLanguage(languageCode: string): string {
  return languageCode.trim().toLocaleLowerCase().replace(/_/g, "-");
}

export function makeTtsCacheKey(input: TtsCacheKey): string {
  return createHash("sha256").update(JSON.stringify({
    provider: input.provider.trim(),
    voice: input.voice?.trim() ?? "",
    model: input.model?.trim() ?? "",
    languageCode: normalizeTtsLanguage(input.languageCode),
    text: input.text,
    format: input.format.trim().toLocaleLowerCase(),
  })).digest("hex");
}

export class TtsCache {
  readonly directory: string;
  private readonly maxBytes: number;
  private readonly maxAgeMs: number;
  private readonly now: () => number;

  constructor(options: TtsCacheOptions = {}) {
    this.directory = options.directory ?? options.rootDir ?? defaultCacheDirectory();
    this.maxBytes = options.maxBytes ?? DEFAULT_MAX_BYTES;
    this.maxAgeMs = options.maxAgeMs ?? DEFAULT_MAX_AGE_MS;
    this.now = options.now ?? Date.now;
  }

  async get(key: TtsCacheKey, token?: TtsSessionToken): Promise<TtsAudio | null> {
    if (token && !token.isCurrent()) return null;
    const path = this.pathFor(key);
    try {
      const info = await stat(path);
      if (this.isExpired(info.mtimeMs)) {
        await rm(path, { force: true });
        return null;
      }
      const data = new Uint8Array(await readFile(path));
      if (token && !token.isCurrent()) return null;
      return { data, format: key.format, mimeType: mimeTypeFor(key.format) };
    } catch (error) {
      if (isMissing(error)) return null;
      throw error;
    }
  }

  /** Atomically stores audio. Returns false when the session became stale. */
  async set(key: TtsCacheKey, audio: TtsAudio, token?: TtsSessionToken): Promise<boolean> {
    if (token && !token.isCurrent()) return false;
    await mkdir(this.directory, { recursive: true });
    const destination = this.pathFor(key);
    const temporary = join(this.directory, `.${makeTtsCacheKey(key)}.${process.pid}.${Math.random().toString(16).slice(2)}.tmp`);
    try {
      await writeFile(temporary, audio.data);
      if (token && !token.isCurrent()) {
        await rm(temporary, { force: true });
        return false;
      }
      await rename(temporary, destination);
      await this.cleanup();
      return true;
    } catch (error) {
      await rm(temporary, { force: true }).catch(() => undefined);
      throw error;
    }
  }

  async cleanup(): Promise<void> {
    let files: Array<{ path: string; size: number; mtimeMs: number }> = [];
    try {
      const names = (await readdir(this.directory)).filter((name) => name.endsWith(".tts"));
      files = await Promise.all(names.map(async (name) => {
          const path = join(this.directory, name);
          const info = await stat(path);
          return { path, size: info.size, mtimeMs: info.mtimeMs };
        }));
    } catch (error) {
      if (isMissing(error)) return;
      throw error;
    }
    const cutoff = this.now() - this.maxAgeMs;
    const retained = files.filter((file) => file.mtimeMs >= cutoff).sort((a, b) => b.mtimeMs - a.mtimeMs);
    let total = 0;
    for (const file of retained) {
      if (total + file.size > this.maxBytes) await rm(file.path, { force: true });
      else total += file.size;
    }
    for (const file of files) if (file.mtimeMs < cutoff) await rm(file.path, { force: true });
  }

  private pathFor(key: TtsCacheKey): string {
    return join(this.directory, `${makeTtsCacheKey(key)}.tts`);
  }

  private isExpired(mtimeMs: number): boolean { return mtimeMs < this.now() - this.maxAgeMs; }
}

function defaultCacheDirectory(): string {
  if (process.platform === "win32") return join(process.env.LOCALAPPDATA ?? join(homedir(), "AppData", "Local"), "VocabHelper", "tts");
  if (process.platform === "darwin") return join(homedir(), "Library", "Caches", "VocabHelper", "tts");
  return join(process.env.XDG_CACHE_HOME ?? join(homedir(), ".cache"), "vocabhelper", "tts");
}

function mimeTypeFor(format: string): string | undefined {
  return format.toLowerCase() === "wav" || format.toLowerCase() === "wave" ? "audio/wav" : undefined;
}

function isMissing(error: unknown): boolean { return Boolean(error && typeof error === "object" && "code" in error && error.code === "ENOENT"); }

export function descriptorForCache(descriptor: TtsCacheDescriptor | undefined, format: string): Pick<TtsCacheKey, "voice" | "model" | "format"> {
  return { voice: descriptor?.voice, model: descriptor?.model, format: descriptor?.format ?? format };
}
