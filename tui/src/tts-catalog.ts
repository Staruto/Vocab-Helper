import { NullTtsProvider, type TtsProviderRegistration } from "./tts.js";
import { WindowsJapaneseTtsProvider } from "./windows-japanese-tts.js";
import { VoicevoxJapaneseTtsProvider } from "./voicevox-ja-tts.js";
import { AzureSpeechJapaneseTtsProvider } from "./azure-speech-ja-tts.js";

export const WINDOWS_SAPI_JA_PROVIDER_ID = "windows-sapi-ja";
export const NULL_TTS_PROVIDER_ID = "null";
export const VOICEVOX_JA_PROVIDER_ID = "voicevox-ja";
export const AZURE_SPEECH_JA_PROVIDER_ID = "azure-speech-ja";

/** Construct the application catalog in stable display order. */
export function createTtsProviderCatalog(): TtsProviderRegistration[] {
  return [
    { id: WINDOWS_SAPI_JA_PROVIDER_ID, label: "Windows Japanese SAPI", settingsLabel: "windows sapi", provider: new WindowsJapaneseTtsProvider() },
    { id: NULL_TTS_PROVIDER_ID, label: "Disabled (NullTTS)", settingsLabel: "disabled", provider: new NullTtsProvider() },
    { id: VOICEVOX_JA_PROVIDER_ID, label: "VOICEVOX Japanese", settingsLabel: "voicevox ja", cycleWhenUnavailable: false, provider: new VoicevoxJapaneseTtsProvider() },
    { id: AZURE_SPEECH_JA_PROVIDER_ID, label: "Azure Speech Japanese", settingsLabel: "azure speech ja", cycleWhenUnavailable: false, provider: new AzureSpeechJapaneseTtsProvider() },
  ];
}
