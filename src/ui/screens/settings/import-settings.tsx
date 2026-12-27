import { SettingRowsPanel, type SettingsPanel } from "./settings-panel.js";

export function ImportSettings({ panel, path, changed, onChange }: { panel: SettingsPanel; path: string; changed: boolean; onChange: (path: string) => void }): JSX.Element {
  return <SettingRowsPanel panel={panel} rows={[{
    kind: "text", label: "Default import file", value: path, changed, onChange,
    display: path || "Not set",
    detail: "UTF-8 .txt file that /import opens first. It is checked when you save.",
    normalize: (value) => value.trim(),
  }]} />;
}
