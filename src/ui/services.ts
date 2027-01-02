import { VocabularyBackend } from "../data/backend.js";
import type { OrchestrationCapabilities } from "../state/orchestration.js";
import { createOrchestrationCapabilities } from "../state/orchestration-runner.js";
import { TtsEngineConfigStore } from "../tts/tts-engine-config.js";
import { TtsEngineStatusStore } from "../tts/tts-status.js";
import { withPictures } from "./pictures/pictures.js";

export const backend = new VocabularyBackend();
const capabilities = createOrchestrationCapabilities(backend);
export const orchestrationCapabilities: OrchestrationCapabilities = {
  ...capabilities,
  practice: { ...capabilities.practice, selectPracticeQuestions: (id, settings) => withPictures(backend.getWorkbook(id)!, capabilities.practice.selectPracticeQuestions(id, settings)) },
};
export const ttsEngineConfig = new TtsEngineConfigStore();
export const ttsStatus = new TtsEngineStatusStore(ttsEngineConfig);
