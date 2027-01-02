import { stepMode, TEST_MODE_DETAILS, TEST_MODE_NAMES, TEST_TYPE_DETAILS, TEST_TYPE_NAMES, type TestSettings as TestSettingsValues, type TestType } from "../../../domain/questions.js";
import { SettingRowsPanel, type SettingRowDefinition, type SettingsPanel } from "./settings-panel.js";

function parseWords(value: string): number {
  const words = Number(value);
  if (!/^\s*\d+\s*$/.test(value) || !Number.isSafeInteger(words) || words === 0) throw new Error("Enter a whole number above 0.");
  return words;
}

/** `types` are the ones that the workbook can use. */
export function TestSettings({ panel, types, hasGoal, draft, saved, onChange }: { panel: SettingsPanel; types: TestType[]; hasGoal: boolean; draft: TestSettingsValues; saved: TestSettingsValues; onChange: (draft: TestSettingsValues) => void }): JSX.Element {
  function toggle(type: TestType, on: boolean): void {
    const chosen = types.filter((item) => item === type ? on : draft.types.includes(item));
    if (chosen.length) onChange({ ...draft, types: chosen });
    else panel.setNotice({ text: "At least one type of question stays on.", tone: "hint" });
  }
  return <SettingRowsPanel panel={panel} rows={[
    {
      kind: "choice", label: "Mode", value: TEST_MODE_NAMES[draft.mode], changed: draft.mode !== saved.mode,
      detail: draft.mode === "auto" && !hasGoal ? "Auto needs a daily goal from General. Without one, it works like Learn." : TEST_MODE_DETAILS[draft.mode],
      onStep: (step) => onChange({ ...draft, mode: stepMode(draft.mode, step) }),
    },
    ...types.map((type): SettingRowDefinition => ({
      kind: "toggle", label: `${TEST_TYPE_NAMES[type]} questions`, value: draft.types.includes(type), changed: draft.types.includes(type) !== saved.types.includes(type),
      detail: TEST_TYPE_DETAILS[type],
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
