import { CORRECT_REVIEW_DAYS, LONGER_REVIEW_DAYS, STARRED_REVIEW_DAYS } from "../../../domain/calendar.js";
import { LIKELY_KNOWN_STREAK, WELL_KNOWN_STREAK } from "../../../domain/streak.js";
import { parseDailyGoalInput } from "../../display/workbook-display.js";
import { SettingRowsPanel, type SettingsPanel } from "./settings-panel.js";

export type GeneralSettingsDraft = { name: string; goal: string; longerWaits: boolean };

export function GeneralSettings({ panel, draft, saved, onChange }: { panel: SettingsPanel; draft: GeneralSettingsDraft; saved: GeneralSettingsDraft; onChange: (draft: GeneralSettingsDraft) => void }): JSX.Element {
  const { name, goal, longerWaits } = draft;
  return <SettingRowsPanel panel={panel} rows={[
    {
      kind: "text", label: "Name", value: name, changed: name !== saved.name, display: name,
      detail: "The workbook's name in the menu.",
      normalize: (value) => {
        if (!value.trim()) throw new Error("A workbook needs a name.");
        return value.trim();
      },
      onChange: (value) => onChange({ ...draft, name: value }),
    },
    {
      kind: "text", label: "Daily goal", value: goal, changed: goal !== saved.goal,
      display: goal ? `${goal} word${goal === "1" ? "" : "s"} per day` : "No goal",
      detail: "Words to practice in this workbook each day. Leave it empty for no goal.",
      normalize: (value) => parseDailyGoalInput(value)?.toString() ?? "",
      onChange: (value) => onChange({ ...draft, goal: value }),
    },
    {
      kind: "toggle", label: "Longer waits", value: longerWaits, changed: longerWaits !== saved.longerWaits,
      detail: longerWaits
        ? `Words right ${LIKELY_KNOWN_STREAK} times in a row wait ${LONGER_REVIEW_DAYS} days, and ${WELL_KNOWN_STREAK} times ${STARRED_REVIEW_DAYS} days.`
        : `Words without a star wait ${CORRECT_REVIEW_DAYS} days at most, however often they were right.`,
      onChange: (value) => onChange({ ...draft, longerWaits: value }),
    },
  ]} />;
}
