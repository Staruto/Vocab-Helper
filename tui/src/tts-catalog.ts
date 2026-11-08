import { NullTtsProvider, type TtsProviderRegistration } from "./tts.js";
import { WindowsJapaneseTtsProvider } from "./windows-japanese-tts.js";

export const WINDOWS_SAPI_JA_PROVIDER_ID = "windows-sapi-ja";
export const NULL_TTS_PROVIDER_ID = "null";

/** Construct the application catalog in stable display order. */
export function createTtsProviderCatalog(): TtsProviderRegistration[] {
  return [
    { id: WINDOWS_SAPI_JA_PROVIDER_ID, label: "Windows Japanese SAPI", settingsLabel: "windows sapi", provider: new WindowsJapaneseTtsProvider() },
    { id: NULL_TTS_PROVIDER_ID, label: "Disabled (NullTTS)", settingsLabel: "disabled", provider: new NullTtsProvider() },
  ];
}
