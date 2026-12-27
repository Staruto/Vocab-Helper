import { VocabularyBackend } from "../data/backend.js";
import { createOrchestrationCapabilities } from "../state/orchestration-runner.js";
import { TtsEngineConfigStore } from "../tts/tts-engine-config.js";
import { TtsEngineStatusStore } from "../tts/tts-status.js";

export const backend = new VocabularyBackend();
export const orchestrationCapabilities = createOrchestrationCapabilities(backend);
export const ttsEngineConfig = new TtsEngineConfigStore();
export const ttsStatus = new TtsEngineStatusStore(ttsEngineConfig);
