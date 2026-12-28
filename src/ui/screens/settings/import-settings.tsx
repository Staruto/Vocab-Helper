import type { ImportDefaults } from "../../../data/db.js";
import { SettingRowsPanel, type SettingsPanel } from "./settings-panel.js";

export type ImportSettingsDraft = ImportDefaults & { path: string };

function sourceDetail({ source, path }: ImportSettingsDraft): string {
  if (source === "paste") return "/import opens the text editor. You can switch to a file there.";
  return path ? "/import opens the default file. You can switch to pasted text there." : "/import opens the text editor until you set a default file.";
}

export function ImportSettings({ panel, draft, saved, onChange }: { panel: SettingsPanel; draft: ImportSettingsDraft; saved: ImportSettingsDraft; onChange: (draft: ImportSettingsDraft) => void }): JSX.Element {
  return <SettingRowsPanel panel={panel} rows={[
    {
      kind: "toggle", label: "Source", names: ["File", "Paste"], value: draft.source === "file", changed: draft.source !== saved.source,
      detail: sourceDetail(draft),
      onChange: (file) => onChange({ ...draft, source: file ? "file" : "paste" }),
    },
    {
      kind: "text", label: "Default import file", value: draft.path, changed: draft.path !== saved.path,
      display: draft.path || "Not set",
      detail: "UTF-8 .txt file for the File source. It is checked when you save.",
      normalize: (value) => value.trim(),
      onChange: (path) => onChange({ ...draft, path }),
    },
    {
      kind: "toggle", label: "Test data", names: ["Keep", "Reset"], value: draft.preserveTestData, changed: draft.preserveTestData !== saved.preserveTestData,
      detail: `${draft.preserveTestData ? "Changed words keep their learning record." : "Changed words start as untested."} You can choose again in each import.`,
      onChange: (preserveTestData) => onChange({ ...draft, preserveTestData }),
    },
  ]} />;
}
