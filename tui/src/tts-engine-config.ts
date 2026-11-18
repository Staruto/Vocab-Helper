import { randomUUID } from "node:crypto";
import { readFileSync } from "node:fs";
import { mkdir, rename, rm, writeFile } from "node:fs/promises";
import { homedir } from "node:os";
import { join } from "node:path";

export const DEFAULT_VOICEVOX_ENDPOINT = "http://127.0.0.1:50021";
export const DEFAULT_AZURE_VOICE = "ja-JP-NanamiNeural";
export const AZURE_KEY_ENV = "VOCAB_HELPER_AZURE_SPEECH_KEY";
export const DEFAULT_VOICEVOX_SPEED = 1;
export const MIN_VOICEVOX_SPEED = 0.5;
export const MAX_VOICEVOX_SPEED = 2;

export type VoicevoxVoice = { endpoint: string; styleId: number; character: string; style: string };
export type EnginePreferences = {
  voicevox: { endpoint?: string; voice?: VoicevoxVoice; speed?: number };
  azure: { region?: string; voice?: string };
};
export type ConfigurableEngine = keyof EnginePreferences;

export function normalizeVoicevoxEndpoint(value: string): string {
  try {
    const address = value.trim();
    if (!/^https?:\/\//i.test(address) || /[\s\\?#]/.test(address)) throw new Error();
    const url = new URL(address);
    if (!url.host || url.username || url.password || /^https?:\/\/[^/]*@/i.test(address)) throw new Error();
    return url.href.replace(/\/+$/, "");
  } catch {
    throw new Error("Enter an HTTP or HTTPS endpoint without credentials, a query, or a fragment.");
  }
}

export function normalizeAzureRegion(value: string): string {
  const region = value.trim().toLowerCase();
  if (!/^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?$/.test(region)) {
    throw new Error("Enter an Azure region such as japaneast.");
  }
  return region;
}

export function isEngineLabel(value: unknown): value is string {
  return typeof value === "string" && value.trim().length > 0 && !/[\x00-\x1f\x7f-\x9f\u2028\u2029]/u.test(value);
}

export function isVoicevoxStyleId(value: unknown): value is number {
  return typeof value === "number" && Number.isSafeInteger(value) && value >= 0;
}

function usableEndpoint(value: string): string {
  try { return normalizeVoicevoxEndpoint(value); }
  catch { return ""; }
}

export function effectiveVoicevox(preferences: EnginePreferences["voicevox"], env = process.env) {
  const envEndpoint = usableEndpoint(env.VOCAB_HELPER_VOICEVOX_ENDPOINT?.trim() || DEFAULT_VOICEVOX_ENDPOINT);
  const endpoint = preferences.endpoint === undefined ? envEndpoint : usableEndpoint(preferences.endpoint);
  const voice = preferences.voice?.endpoint === endpoint ? preferences.voice : undefined;
  const envStyle = env.VOCAB_HELPER_VOICEVOX_SPEAKER?.trim();
  const envStyleId = envStyle && /^\d+$/.test(envStyle) ? Number(envStyle) : undefined;
  const inheritedStyle = endpoint && endpoint === envEndpoint && isVoicevoxStyleId(envStyleId) ? envStyleId : undefined;
  return { endpoint, speaker: voice?.styleId ?? inheritedStyle, voice, speed: preferences.speed ?? DEFAULT_VOICEVOX_SPEED };
}

export function effectiveAzure(preferences: EnginePreferences["azure"], env = process.env) {
  let region = preferences.region ?? "";
  if (preferences.region === undefined && env.VOCAB_HELPER_AZURE_SPEECH_REGION?.trim()) {
    try { region = normalizeAzureRegion(env.VOCAB_HELPER_AZURE_SPEECH_REGION); } catch { /* Leave invalid inherited regions unconfigured. */ }
  }
  const envVoice = env.VOCAB_HELPER_AZURE_SPEECH_VOICE;
  return { region, voice: preferences.voice ?? (isEngineLabel(envVoice) ? envVoice.trim() : DEFAULT_AZURE_VOICE) };
}

export function voicevoxVoiceLabel(preferences: EnginePreferences["voicevox"], env = process.env): string {
  const { voice, speaker } = effectiveVoicevox(preferences, env);
  if (voice) return `${voice.character} › ${voice.style}`;
  return speaker === undefined ? "Choose voice…" : "From environment";
}

function record(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== "object" || Array.isArray(value)) throw new Error("Invalid engine settings.");
  return value as Record<string, unknown>;
}

function readVoicevoxPreferences(value: unknown): EnginePreferences["voicevox"] {
  const { endpoint, voice, speed } = record(value);
  const preferences: EnginePreferences["voicevox"] = {};
  if (endpoint !== undefined) {
    if (typeof endpoint !== "string") throw new Error("Enter a VOICEVOX endpoint.");
    preferences.endpoint = normalizeVoicevoxEndpoint(endpoint);
  }
  if (voice !== undefined) {
    const { endpoint: voiceEndpoint, styleId, character, style } = record(voice);
    if (typeof voiceEndpoint !== "string" || !isVoicevoxStyleId(styleId) || !isEngineLabel(character) || !isEngineLabel(style)) {
      throw new Error("Choose a VOICEVOX voice from the picker.");
    }
    preferences.voice = { endpoint: normalizeVoicevoxEndpoint(voiceEndpoint), styleId, character: character.trim(), style: style.trim() };
  }
  if (speed !== undefined) {
    if (typeof speed !== "number" || speed < MIN_VOICEVOX_SPEED || speed > MAX_VOICEVOX_SPEED || !Number.isInteger(speed * 10)) {
      throw new Error("Choose a VOICEVOX speed from 0.5× to 2.0×.");
    }
    preferences.speed = speed;
  }
  return preferences;
}

function readAzurePreferences(value: unknown): EnginePreferences["azure"] {
  const { region, voice } = record(value);
  const preferences: EnginePreferences["azure"] = {};
  if (region !== undefined) {
    if (typeof region !== "string") throw new Error("Enter an Azure region such as japaneast.");
    preferences.region = normalizeAzureRegion(region);
  }
  if (voice !== undefined) {
    if (!isEngineLabel(voice)) throw new Error("Enter an Azure voice name such as ja-JP-NanamiNeural.");
    preferences.voice = voice.trim();
  }
  return preferences;
}

export function defaultTtsConfigDirectory(platform = process.platform, env = process.env, home = homedir()): string {
  if (platform === "win32") return join(env.LOCALAPPDATA || join(home, "AppData", "Local"), "VocabHelper");
  if (platform === "darwin") return join(home, "Library", "Application Support", "VocabHelper");
  return join(env.XDG_CONFIG_HOME || join(home, ".config"), "vocabhelper");
}

const preferenceFiles = { voicevox: "tts-voicevox.json", azure: "tts-azure.json" } as const;
const preferenceReaders: { [Engine in ConfigurableEngine]: (value: unknown) => EnginePreferences[Engine] } = {
  voicevox: readVoicevoxPreferences,
  azure: readAzurePreferences,
};

export function validateEnginePreferences<Engine extends ConfigurableEngine>(engine: Engine, value: unknown): EnginePreferences[Engine] {
  return preferenceReaders[engine](value);
}

export class TtsEngineConfigStore {
  private current: EnginePreferences = { voicevox: {}, azure: {} };
  private readonly loadErrors = new Set<ConfigurableEngine>();

  constructor(private readonly directory = defaultTtsConfigDirectory()) {
    this.current.voicevox = this.read("voicevox");
    this.current.azure = this.read("azure");
  }

  get preferences(): Readonly<EnginePreferences> { return this.current; }

  hasLoadError(engine: ConfigurableEngine): boolean { return this.loadErrors.has(engine); }

  async save<Engine extends ConfigurableEngine>(engine: Engine, draft: EnginePreferences[Engine]): Promise<void> {
    const preferences = validateEnginePreferences(engine, draft);
    const destination = join(this.directory, preferenceFiles[engine]);
    const temporary = `${destination}.${randomUUID()}.tmp`;
    try {
      await mkdir(this.directory, { recursive: true, mode: 0o700 });
      await writeFile(temporary, `${JSON.stringify(preferences, null, 2)}\n`, { flag: "wx", mode: 0o600 });
      await rename(temporary, destination);
    } catch {
      await rm(temporary, { force: true }).catch(() => undefined);
      throw new Error("Could not save engine settings to the user config directory.");
    }
    this.current = { ...this.current, [engine]: preferences };
    this.loadErrors.delete(engine);
  }

  private read<Engine extends ConfigurableEngine>(engine: Engine): EnginePreferences[Engine] {
    try {
      const value: unknown = JSON.parse(readFileSync(join(this.directory, preferenceFiles[engine]), "utf8"));
      return validateEnginePreferences(engine, value);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== "ENOENT") this.loadErrors.add(engine);
      return {};
    }
  }
}
