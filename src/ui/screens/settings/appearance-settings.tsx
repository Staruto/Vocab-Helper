import type { AppearanceSettings as Appearance } from "../../../data/db.js";
import { SettingRowsPanel, type SettingsPanel } from "./settings-panel.js";

export function AppearanceSettings({ panel, draft, saved, onChange }: { panel: SettingsPanel; draft: Appearance; saved: Appearance; onChange: (draft: Appearance) => void }): JSX.Element {
  return <SettingRowsPanel panel={panel} rows={[
    {
      kind: "toggle", label: "Tier colors", value: draft.tierColors, changed: draft.tierColors !== saved.tierColors,
      detail: "Color words in the list by how well you know them.",
      onChange: (tierColors) => onChange({ ...draft, tierColors }),
    },
    {
      kind: "toggle", label: "Tier-colored selection", value: draft.tierSelection, changed: draft.tierSelection !== saved.tierSelection,
      detail: draft.tierColors ? "Highlight the selected word in its tier color instead of white." : "Has no effect while Tier colors is off.",
      onChange: (tierSelection) => onChange({ ...draft, tierSelection }),
    },
    {
      kind: "toggle", label: "Stars in the list", value: draft.listStars, changed: draft.listStars !== saved.listStars,
      detail: "Show ★ after starred words. Word details always show it.",
      onChange: (listStars) => onChange({ ...draft, listStars }),
    },
    {
      kind: "toggle", label: "Review marks in the list", value: draft.listReviewMarks, changed: draft.listReviewMarks !== saved.listReviewMarks,
      detail: "Show △ after words marked to review soon. Word details always show it.",
      onChange: (listReviewMarks) => onChange({ ...draft, listReviewMarks }),
    },
    {
      kind: "toggle", label: "Workbook homepage progress", value: draft.homepageProgress, changed: draft.homepageProgress !== saved.homepageProgress,
      detail: "Show today's count and progress bar beside the workbook name.",
      onChange: (homepageProgress) => onChange({ ...draft, homepageProgress }),
    },
  ]} />;
}
