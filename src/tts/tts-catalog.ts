import { NullTtsProvider, TtsRouter, type TtsProviderRegistration } from "./tts.js";
import { WindowsJapaneseTtsProvider } from "./providers/windows-japanese-tts.js";
import { VoicevoxJapaneseTtsProvider } from "./providers/voicevox-ja-tts.js";
import { AzureSpeechJapaneseTtsProvider } from "./providers/azure-speech-ja-tts.js";
import { PhononTtsProvider } from "./providers/phonon-en-tts.js";
import { effectiveAzure, effectivePhonon, effectiveVoicevox, NO_ENGINE_PREFERENCES, validateEnginePreferences, voicevoxEngines, type ConfigurableEngine,
  type EnginePreferences, type VoicevoxEngine } from "./tts-engine-config.js";
import type { AudioPlayer } from "./audio-player.js";
import type { TtsEngineStatusStore } from "./tts-status.js";

export const WINDOWS_SAPI_JA_PROVIDER_ID = "windows-sapi-ja";
export const NULL_TTS_PROVIDER_ID = "null";
export const VOICEVOX_JA_PROVIDER_ID = "voicevox-ja";
export const AIVISSPEECH_JA_PROVIDER_ID = "aivisspeech-ja";
export const AZURE_SPEECH_JA_PROVIDER_ID = "azure-speech-ja";
export const PHONON_EN_PROVIDER_ID = "phonon-en";

export type TtsEngineId = typeof WINDOWS_SAPI_JA_PROVIDER_ID | typeof VOICEVOX_JA_PROVIDER_ID | typeof AIVISSPEECH_JA_PROVIDER_ID
  | typeof AZURE_SPEECH_JA_PROVIDER_ID | typeof PHONON_EN_PROVIDER_ID;
export type TtsLanguage = "JP" | "EN";

type EngineProvider = WindowsJapaneseTtsProvider | VoicevoxJapaneseTtsProvider | AzureSpeechJapaneseTtsProvider | PhononTtsProvider;
type EngineDefinition = {
  id: TtsEngineId;
  label: string;
  modelName: string;
  hosting: "local" | "cloud";
  language: TtsLanguage;
  /** Always speaks its language, as the only engine for it. The chosen engine speaks Japanese. */
  automatic?: boolean;
  editor?: ConfigurableEngine;
  isSupported(platform: NodeJS.Platform): boolean;
  create(preferences: EnginePreferences, platform: NodeJS.Platform, fetcher?: typeof fetch): EngineProvider;
};

function voicevoxEngine(id: TtsEngineId, engine: VoicevoxEngine): EngineDefinition {
  const { name } = voicevoxEngines[engine];
  return {
    id, label: `${name} Japanese`, modelName: name, hosting: "local", language: "JP", editor: engine,
    isSupported: () => true,
    create(preferences, _platform, fetcher) {
      const { endpoint, speaker, voice, speed } = effectiveVoicevox(preferences[engine], engine);
      return new VoicevoxJapaneseTtsProvider({ engine, endpoint, speaker, speakerUuid: voice?.speakerUuid, speedScale: speed, fetch: fetcher });
    },
  };
}

const engines: readonly EngineDefinition[] = [
  voicevoxEngine(VOICEVOX_JA_PROVIDER_ID, "voicevox"),
  voicevoxEngine(AIVISSPEECH_JA_PROVIDER_ID, "aivis"),
  {
    id: WINDOWS_SAPI_JA_PROVIDER_ID, label: "Windows Japanese SAPI", modelName: "Windows SAPI", hosting: "local", language: "JP",
    isSupported: (platform) => platform === "win32",
    create: (_preferences, platform) => new WindowsJapaneseTtsProvider({ platform }),
  },
  {
    id: AZURE_SPEECH_JA_PROVIDER_ID, label: "Azure Speech Japanese", modelName: "Azure Speech", hosting: "cloud", language: "JP", editor: "azure",
    isSupported: () => true,
    create: (preferences, _platform, fetcher) => new AzureSpeechJapaneseTtsProvider({ ...effectiveAzure(preferences.azure), fetch: fetcher }),
  },
  {
    id: PHONON_EN_PROVIDER_ID, label: "Phonon English", modelName: "Phonon", hosting: "local", language: "EN", automatic: true, editor: "phonon",
    isSupported: () => true,
    create: (preferences) => new PhononTtsProvider(effectivePhonon(preferences.phonon)),
  },
];

export function supportedTtsEngines(platform = process.platform): readonly EngineDefinition[] {
  return engines.filter((engine) => engine.isSupported(platform));
}

export function unsupportedTtsEngineNotice(providerId: string, platform = process.platform): string | undefined {
  const engine = engines.find((item) => item.id === providerId);
  if (engine && !engine.isSupported(platform)) return `${engine.modelName} isn't available on this platform. Choose another engine.`;
}

function engineForEditor(editor: ConfigurableEngine): EngineDefinition {
  return engines.find((engine) => engine.editor === editor)!;
}

export function providerIdForEditor(editor: ConfigurableEngine): TtsEngineId { return engineForEditor(editor).id; }

export function createTtsProviderCatalog(preferences: EnginePreferences = NO_ENGINE_PREFERENCES, platform = process.platform): TtsProviderRegistration[] {
  return [
    ...supportedTtsEngines(platform).map(({ id, label, modelName, hosting, automatic, create }) => ({
      id, label, modelName, hosting, automatic, provider: create(preferences, platform),
    })),
    { id: NULL_TTS_PROVIDER_ID, label: "Disabled (NullTTS)", modelName: "Disabled", provider: new NullTtsProvider() },
  ];
}

const sampleTexts: Record<TtsLanguage, string> = {
  JP: "こんにちは。これは音声のテストです。",
  EN: "Hello. This is how your words will sound.",
};

export function createTtsVoicePreview(engine: ConfigurableEngine, preferences: EnginePreferences, audioPlayer?: AudioPlayer, status?: TtsEngineStatusStore) {
  const { id: providerId, language } = engineForEditor(engine);
  const validated = { ...preferences, [engine]: validateEnginePreferences(engine, preferences[engine]) };
  const router = new TtsRouter(createTtsProviderCatalog(validated), providerId, {
    audioPlayer, cacheEnabled: false, observeSynthesis: () => status?.observeSynthesis(providerId, validated),
  });
  const configurationError = router.configurationErrorForLanguage(language);
  if (configurationError) throw new Error(configurationError);
  if (router.selectedProviderId !== providerId) throw new Error("The selected engine is unavailable.");
  if (process.platform !== "win32" && !audioPlayer) throw new Error("Test playback is available on Windows.");
  return {
    play: () => router.speak({ languageCode: language, text: sampleTexts[language] }),
    stop: () => router.stop(),
  };
}
