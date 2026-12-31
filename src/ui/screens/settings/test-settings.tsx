import { TEST_TYPES, TEST_TYPE_NAMES, type TestSettings as TestSettingsValues, type TestType } from "../../../domain/questions.js";
import { SettingRowsPanel, type SettingRowDefinition, type SettingsPanel } from "./settings-panel.js";

const TYPE_DETAILS: Record<TestType, string> = {
  meaning: "See the meaning, write the word.",
  sentence: "Fill the blank in an example sentence. Words without one use a collocation.",
};

function parseWords(value: string): number {
  const words = Number(value);
  if (!/^\s*\d+\s*$/.test(value) || !Number.isSafeInteger(words) || words === 0) throw new Error("Enter a whole number above 0.");
  return words;
}

export function TestSettings({ panel, draft, saved, onChange }: { panel: SettingsPanel; draft: TestSettingsValues; saved: TestSettingsValues; onChange: (draft: TestSettingsValues) => void }): JSX.Element {
  function toggle(type: TestType, on: boolean): void {
    const types = TEST_TYPES.filter((item) => item === type ? on : draft.types.includes(item));
    if (types.length) onChange({ ...draft, types });
    else panel.setNotice({ text: "At least one type of question stays on.", tone: "hint" });
  }
  return <SettingRowsPanel panel={panel} rows={[
    ...TEST_TYPES.map((type): SettingRowDefinition => ({
      kind: "toggle", label: `${TEST_TYPE_NAMES[type]} questions`, value: draft.types.includes(type), changed: draft.types.includes(type) !== saved.types.includes(type),
      detail: TYPE_DETAILS[type],
      onChange: (on) => toggle(type, on),
    })),
    {
      kind: "text", label: "Words per test", value: String(draft.words), display: String(draft.words), changed: draft.words !== saved.words,
      detail: "How many words /test asks. Add a number for one test, such as /test 30.",
      normalize: (value) => String(parseWords(value)),
      onChange: (value) => onChange({ ...draft, words: Number(value) }),
    },
  ]} />;
}
