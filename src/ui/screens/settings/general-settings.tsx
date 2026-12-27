import { parseDailyGoalInput } from "../../display/workbook-display.js";
import { SettingRowsPanel, type SettingsPanel } from "./settings-panel.js";

export function GeneralSettings({ panel, goal, changed, onChange }: { panel: SettingsPanel; goal: string; changed: boolean; onChange: (goal: string) => void }): JSX.Element {
  return <SettingRowsPanel panel={panel} rows={[{
    kind: "text", label: "Daily goal", value: goal, changed, onChange,
    display: goal ? `${goal} word${goal === "1" ? "" : "s"} per day` : "No goal",
    detail: "Words to practice in this workbook each day. Leave it empty for no goal.",
    normalize: (value) => parseDailyGoalInput(value)?.toString() ?? "",
  }]} />;
}
