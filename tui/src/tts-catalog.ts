import { NullTtsProvider, TtsRouter, type TtsProviderRegistration } from "./tts.js";
import { WindowsJapaneseTtsProvider } from "./windows-japanese-tts.js";
import { VoicevoxJapaneseTtsProvider } from "./voicevox-ja-tts.js";
import { AzureSpeechJapaneseTtsProvider } from "./azure-speech-ja-tts.js";
import { AZURE_KEY_ENV, effectiveAzure, effectiveVoicevox, validateEnginePreferences, type ConfigurableEngine, type EnginePreferences } from "./tts-engine-config.js";
import type { AudioPlayer } from "./audio-player.js";

export const WINDOWS_SAPI_JA_PROVIDER_ID = "windows-sapi-ja";
export const NULL_TTS_PROVIDER_ID = "null";
export const VOICEVOX_JA_PROVIDER_ID = "voicevox-ja";
export const AZURE_SPEECH_JA_PROVIDER_ID = "azure-speech-ja";

/** Construct the application catalog in stable display order. */
export function createTtsProviderCatalog(preferences: EnginePreferences = { voicevox: {}, azure: {} }): TtsProviderRegistration[] {
  const voicevox = effectiveVoicevox(preferences.voicevox);
  return [
    { id: WINDOWS_SAPI_JA_PROVIDER_ID, label: "Windows Japanese SAPI", modelName: "Windows SAPI", hosting: "local", settingsLabel: "windows sapi", provider: new WindowsJapaneseTtsProvider() },
    { id: NULL_TTS_PROVIDER_ID, label: "Disabled (NullTTS)", modelName: "Disabled", settingsLabel: "disabled", provider: new NullTtsProvider() },
    { id: VOICEVOX_JA_PROVIDER_ID, label: "VOICEVOX Japanese", modelName: "VOICEVOX", hosting: "local", settingsLabel: "voicevox ja", provider: new VoicevoxJapaneseTtsProvider({ endpoint: voicevox.endpoint, speaker: voicevox.speaker ?? "", speedScale: voicevox.speed }) },
    { id: AZURE_SPEECH_JA_PROVIDER_ID, label: "Azure Speech Japanese", modelName: "Azure Speech", hosting: "cloud", settingsLabel: "azure speech ja", provider: new AzureSpeechJapaneseTtsProvider(effectiveAzure(preferences.azure)) },
  ];
}

export function createTtsVoicePreview(engine: ConfigurableEngine, preferences: EnginePreferences, audioPlayer?: AudioPlayer) {
  const providerId = engine === "voicevox" ? VOICEVOX_JA_PROVIDER_ID : AZURE_SPEECH_JA_PROVIDER_ID;
  const validated = { ...preferences, [engine]: validateEnginePreferences(engine, preferences[engine]) };
  const router = new TtsRouter(createTtsProviderCatalog(validated), providerId, { audioPlayer, cacheEnabled: false });
  if (router.selectedProviderId !== providerId) {
    if (engine === "voicevox") throw new Error("Set an endpoint and choose a VOICEVOX voice first.");
    if (!process.env[AZURE_KEY_ENV]?.trim()) throw new Error("Set the Azure Speech key in the environment first.");
    throw new Error("Set an Azure region first.");
  }
  if (process.platform !== "win32" && !audioPlayer) throw new Error("Test playback is available on Windows.");
  return {
    play: () => router.speak({ languageCode: "JP", text: "こんにちは。これは音声のテストです。" }),
    stop: () => router.stop(),
  };
}
