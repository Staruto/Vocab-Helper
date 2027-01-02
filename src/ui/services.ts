import { VocabularyBackend } from "../data/backend.js";
import type { OrchestrationCapabilities } from "../state/orchestration.js";
import { createOrchestrationCapabilities } from "../state/orchestration-runner.js";
import { TtsEngineConfigStore } from "../tts/tts-engine-config.js";
import { TtsEngineStatusStore } from "../tts/tts-status.js";
import { pictureFor, withPictures } from "./pictures/pictures.js";

export const backend = new VocabularyBackend();
const capabilities = createOrchestrationCapabilities(backend);
export const orchestrationCapabilities: OrchestrationCapabilities = {
  ...capabilities,
  practice: { ...capabilities.practice, selectPracticeQuestions: (id, settings) => withPictures(backend.getWorkbook(id)!, capabilities.practice.selectPracticeQuestions(id, settings)) },
};

/** A test of the words that have a picture. Nothing of it is saved, so it can be tried at any time. */
export const pictureTrialCapabilities: OrchestrationCapabilities = {
  ...orchestrationCapabilities,
  practice: {
    selectPracticeQuestions: (id) => {
      const workbook = backend.getWorkbook(id)!;
      const words = backend.listEntries(id).filter((entry) => pictureFor(workbook, entry)).map(({ id }) => ({ id, isNew: false, draw: 0 }));
      return withPictures(workbook, backend.listPracticeQuestions(id, words, ["meaning"]));
    },
    completePracticeSession: (_id, results) => results.map(({ entryId }) => backend.getEntry(entryId)!),
  },
};
export const ttsEngineConfig = new TtsEngineConfigStore();
export const ttsStatus = new TtsEngineStatusStore(ttsEngineConfig);
