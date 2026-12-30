import { EntryRow } from "../data/db.js";

export const AUXILIARY_TEXT_COLOR = "#8a8a8a"; // light gray
export const GRAY_TIER_COLOR = "#777777"; // medium gray
export const TABLE_LINE_COLOR = "#5a5a5a";
export const SELECTED_TEXT_COLOR = "#c5a8ff";
export const SELECTED_ROW_COLOR = "#2a2440"; // background behind a selected row that keeps its own text colors
export const SELECTED_ROW_AUXILIARY_COLOR = "#b0b0b0"; // auxiliary text on that background
export const ACCENT_COLOR = "#b4a0ff"; // focus bars, rules, and add rows
export const FOCUS_BAR_TEXT_COLOR = "#0c0c0c"; // text on a colored bar
export const SHOWN_TEXT_COLOR = "#3fc13f";
export const DANGER_COLOR = "#ff8a80";
export const TAG_BADGE_COLOR = "#5fd7d7";
export const LIST_TAG_COLOR = "#5a9e9e"; // the same hue, quieter than the word beside it
export const STARRED_COLOR = "#7ee787"; // lighter than the green tier
export const YELLOW_TIER_COLOR = "#e5c65f";
export const DIFF_TEXT_COLOR = "#ffffff";
export const DIFF_ADDED_COLOR = "#1c4425"; // backgrounds of added and removed text
export const DIFF_ADDED_WORD_COLOR = "#2f7a45";
export const DIFF_REMOVED_COLOR = "#4a1f27";
export const DIFF_REMOVED_WORD_COLOR = "#8a3646";
export const DIFF_CHANGED_COLOR = "#453a17";

export function tierColor({ tier, starred }: Pick<EntryRow, "tier" | "starred">): string {
  if (tier === "green" && starred) return STARRED_COLOR;
  return tier === "gray" ? GRAY_TIER_COLOR : tier === "green" ? "green" : tier === "yellow" ? YELLOW_TIER_COLOR : "red";
}
