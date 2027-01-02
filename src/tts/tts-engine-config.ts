import { randomUUID } from "node:crypto";
import { readFileSync } from "node:fs";
import { mkdir, rename, rm, writeFile } from "node:fs/promises";
import { homedir } from "node:os";
import { join } from "node:path";

export const DEFAULT_VOICEVOX_ENDPOINT = "http://127.0.0.1:50021";
export const DEFAULT_AIVIS_ENDPOINT = "http://127.0.0.1:10101";
/** The command that Phonon installs. */
export const DEFAULT_PHONON_PROGRAM = "ptts";
export const DEFAULT_PHONON_VOICE = "Harper";
export const DEFAULT_AZURE_VOICE = "ja-JP-NanamiNeural";
export const AZURE_KEY_ENV = "VOCAB_HELPER_AZURE_SPEECH_KEY";
export const DEFAULT_VOICEVOX_SPEED = 1;
export const MIN_VOICEVOX_SPEED = 0.5;
export const MAX_VOICEVOX_SPEED = 2;

export type VoicevoxVoice = { endpoint: string; styleId: number; character: string; style: string; speakerUuid?: string };
export type VoicevoxPreferences = { endpoint?: string; voice?: VoicevoxVoice; speed?: number };
export type EnginePreferences = {
  voicevox: VoicevoxPreferences;
  aivis: VoicevoxPreferences;
  azure: { region?: string; voice?: string };
  phonon: { program?: string; voice?: string };
};
export type ConfigurableEngine = keyof EnginePreferences;
export const NO_ENGINE_PREFERENCES: EnginePreferences = { voicevox: {}, aivis: {}, azure: {}, phonon: {} };

/** The engines that answer like VOICEVOX. */
export const voicevoxEngines = {
  voicevox: { name: "VOICEVOX", defaultEndpoint: DEFAULT_VOICEVOX_ENDPOINT },
  aivis: { name: "AivisSpeech", defaultEndpoint: DEFAULT_AIVIS_ENDPOINT },
} as const;
export type VoicevoxEngine = keyof typeof voicevoxEngines;

export function isVoicevoxEngine(engine: ConfigurableEngine): engine is VoicevoxEngine {
  return engine in voicevoxEngines;
}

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

export function effectiveVoicevox(preferences: VoicevoxPreferences, engine: VoicevoxEngine = "voicevox") {
  const endpoint = usableEndpoint(preferences.endpoint ?? voicevoxEngines[engine].defaultEndpoint);
  const voice = preferences.voice?.endpoint === endpoint ? preferences.voice : undefined;
  return { endpoint, speaker: voice?.styleId, voice, speed: preferences.speed ?? DEFAULT_VOICEVOX_SPEED };
}

export function effectiveAzure(preferences: EnginePreferences["azure"]) {
  return { region: preferences.region?.trim() ?? "", voice: preferences.voice ?? DEFAULT_AZURE_VOICE };
}

export function effectivePhonon(preferences: EnginePreferences["phonon"]) {
  return { program: preferences.program ?? DEFAULT_PHONON_PROGRAM, voice: preferences.voice ?? DEFAULT_PHONON_VOICE };
}

/** The settings that an engine uses, with its defaults. */
export function effectiveEngine(engine: ConfigurableEngine, preferences: Readonly<EnginePreferences>) {
  if (isVoicevoxEngine(engine)) return effectiveVoicevox(preferences[engine], engine);
  return engine === "azure" ? effectiveAzure(preferences.azure) : effectivePhonon(preferences.phonon);
}

/** A path as it was pasted. Windows copies paths with quotes around them. */
export function normalizePhononProgram(value: string): string {
  const program = value.trim().replace(/^"(.*)"$/, "$1").trim();
  if (!isEngineLabel(program)) throw new Error("Enter the path of Phonon's program, such as C:\\Tools\\ptts.exe.");
  return program;
}

export function voicevoxVoiceLabel(preferences: VoicevoxPreferences, engine: VoicevoxEngine = "voicevox"): string {
  const { voice } = effectiveVoicevox(preferences, engine);
  return voice ? `${voice.character} › ${voice.style}` : "Choose voice…";
}

function record(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== "object" || Array.isArray(value)) throw new Error("Invalid engine settings.");
  return value as Record<string, unknown>;
}

function readVoicevoxPreferences(value: unknown, engine: VoicevoxEngine): VoicevoxPreferences {
  const { name } = voicevoxEngines[engine];
  const { endpoint, voice, speed } = record(value);
  const preferences: VoicevoxPreferences = {};
  if (endpoint !== undefined) {
    if (typeof endpoint !== "string") throw new Error(`Enter the ${name} endpoint.`);
    preferences.endpoint = normalizeVoicevoxEndpoint(endpoint);
  }
  if (voice !== undefined) {
    const { endpoint: voiceEndpoint, styleId, character, style, speakerUuid } = record(voice);
    if (typeof voiceEndpoint !== "string" || !isVoicevoxStyleId(styleId) || !isEngineLabel(character) || !isEngineLabel(style)
      || (speakerUuid !== undefined && !isEngineLabel(speakerUuid))) {
      throw new Error(`Choose the ${name} voice from the picker.`);
    }
    preferences.voice = { endpoint: normalizeVoicevoxEndpoint(voiceEndpoint), styleId, character: character.trim(), style: style.trim() };
    if (typeof speakerUuid === "string") preferences.voice.speakerUuid = speakerUuid.trim();
  }
  if (speed !== undefined) {
    if (typeof speed !== "number" || speed < MIN_VOICEVOX_SPEED || speed > MAX_VOICEVOX_SPEED || !Number.isInteger(speed * 10)) {
      throw new Error(`Choose the ${name} speed from 0.5× to 2.0×.`);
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
    if (region.trim()) preferences.region = normalizeAzureRegion(region);
  }
  if (voice !== undefined) {
    if (!isEngineLabel(voice)) throw new Error("Enter an Azure voice name such as ja-JP-NanamiNeural.");
    preferences.voice = voice.trim();
  }
  return preferences;
}

function readPhononPreferences(value: unknown): EnginePreferences["phonon"] {
  const { program, voice } = record(value);
  const preferences: EnginePreferences["phonon"] = {};
  if (program !== undefined) {
    if (typeof program !== "string") throw new Error("Enter the path of Phonon's program.");
    preferences.program = normalizePhononProgram(program);
  }
  if (voice !== undefined) {
    if (!isEngineLabel(voice)) throw new Error("Choose a Phonon voice from the picker.");
    preferences.voice = voice.trim();
  }
  return preferences;
}

export function defaultTtsConfigDirectory(platform = process.platform, env = process.env, home = homedir()): string {
  if (platform === "win32") return join(env.LOCALAPPDATA || join(home, "AppData", "Local"), "VocabHelper");
  if (platform === "darwin") return join(home, "Library", "Application Support", "VocabHelper");
  return join(env.XDG_CONFIG_HOME || join(home, ".config"), "vocabhelper");
}

const preferenceFiles = { voicevox: "tts-voicevox.json", aivis: "tts-aivisspeech.json", azure: "tts-azure.json", phonon: "tts-phonon.json" } as const;
const preferenceReaders: { [Engine in ConfigurableEngine]: (value: unknown) => EnginePreferences[Engine] } = {
  voicevox: (value) => readVoicevoxPreferences(value, "voicevox"),
  aivis: (value) => readVoicevoxPreferences(value, "aivis"),
  azure: readAzurePreferences,
  phonon: readPhononPreferences,
};

export function validateEnginePreferences<Engine extends ConfigurableEngine>(engine: Engine, value: unknown): EnginePreferences[Engine] {
  return preferenceReaders[engine](value);
}

export class TtsEngineConfigStore {
  private current: EnginePreferences;
  private readonly loadErrors = new Set<ConfigurableEngine>();

  constructor(private readonly directory = defaultTtsConfigDirectory()) {
    this.current = { voicevox: this.read("voicevox"), aivis: this.read("aivis"), azure: this.read("azure"), phonon: this.read("phonon") };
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
