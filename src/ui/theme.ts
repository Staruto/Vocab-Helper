import type { EntryRow } from "../data/db.js";
import type { TtsStatusState } from "../tts/tts-status.js";

export const TITLE_COLOR = "cyan"; // page titles and section headings
export const HIGHLIGHT_COLOR = "cyan"; // the word inside its example sentences, and a typed confirmation
export const AUXILIARY_TEXT_COLOR = "#8a8a8a"; // light gray
export const GRAY_TIER_COLOR = "#777777"; // medium gray
export const TABLE_LINE_COLOR = "#5a5a5a";
export const SELECTED_TEXT_COLOR = "#c5a8ff"; // a selected row's name, and what has the focus
export const SELECTED_ROW_COLOR = "#2a2440"; // background behind a selected row; its other texts keep their colors
export const SELECTED_ROW_AUXILIARY_COLOR = "#b0b0b0"; // auxiliary text on that background
export const ACCENT_COLOR = "#b4a0ff"; // rules, add rows, focused filters, and search matches
export const FOCUS_BAR_TEXT_COLOR = "#0c0c0c"; // text on a colored bar
export const SUCCESS_COLOR = "green";
export const ERROR_COLOR = "red";
export const SHOWN_TEXT_COLOR = "#3fc13f";
export const DANGER_COLOR = "#ff8a80";
export const TAG_BADGE_COLOR = "#5fd7d7";
export const LIST_TAG_COLOR = "#5a9e9e"; // the same hue, quieter than the word beside it
export const STARRED_COLOR = "#7ee787"; // lighter than the green tier
export const GREEN_TIER_COLOR = "green";
export const YELLOW_TIER_COLOR = "#e5c65f";
export const RED_TIER_COLOR = "red";
export const DIFF_TEXT_COLOR = "#ffffff";
export const DIFF_ADDED_COLOR = "#1c4425"; // backgrounds of added and removed text
export const DIFF_ADDED_WORD_COLOR = "#2f7a45";
export const DIFF_REMOVED_COLOR = "#4a1f27";
export const DIFF_REMOVED_WORD_COLOR = "#8a3646";
export const DIFF_CHANGED_COLOR = "#453a17";
export const DANGER_ROW_COLOR = DIFF_REMOVED_COLOR; // background behind a selected row that is about to be deleted
/** Backgrounds of a selected word with tier-colored selection on. */
export const TIER_ROW_COLORS: Record<EntryRow["tier"], string> = { gray: "#333333", green: DIFF_ADDED_COLOR, yellow: DIFF_CHANGED_COLOR, red: DIFF_REMOVED_COLOR };

/** Colors that would be hard to read on a selected row's background, and a lighter shade of each. */
const LIGHTER_ON_SELECTED_ROW: Partial<Record<string, string>> = {
  [AUXILIARY_TEXT_COLOR]: SELECTED_ROW_AUXILIARY_COLOR,
  [GRAY_TIER_COLOR]: SELECTED_ROW_AUXILIARY_COLOR,
  [GREEN_TIER_COLOR]: SHOWN_TEXT_COLOR,
  [RED_TIER_COLOR]: DANGER_COLOR,
  [LIST_TAG_COLOR]: "#7cbcbc",
  [TABLE_LINE_COLOR]: GRAY_TIER_COLOR,
};

/** A text color as it appears on a selected row: the same hue, lighter where it needs to be. */
export function selectedRowTextColor(color: string | undefined): string | undefined {
  return color === undefined ? undefined : LIGHTER_ON_SELECTED_ROW[color] ?? color;
}

export function tierColor({ tier, starred }: Pick<EntryRow, "tier" | "starred">): string {
  if (tier === "green" && starred) return STARRED_COLOR;
  return tier === "gray" ? GRAY_TIER_COLOR : tier === "green" ? GREEN_TIER_COLOR : tier === "yellow" ? YELLOW_TIER_COLOR : RED_TIER_COLOR;
}

/** A day's practice: none, below the goal, or enough. */
export function practiceColor(count: number, goal: number | null): string {
  return count === 0 ? GRAY_TIER_COLOR : goal !== null && count < goal ? YELLOW_TIER_COLOR : GREEN_TIER_COLOR;
}

/** Text color of a voice engine's status. */
export const TTS_STATUS_COLORS: Record<TtsStatusState, string> = {
  checking: AUXILIARY_TEXT_COLOR,
  "not-configured": AUXILIARY_TEXT_COLOR,
  configured: "cyan",
  ready: SUCCESS_COLOR,
  unreachable: ERROR_COLOR,
  rejected: ERROR_COLOR,
  error: "yellow",
};
