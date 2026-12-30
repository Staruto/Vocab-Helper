import type { EntryRow } from "../data/db.js";
import type { TtsStatusState } from "../tts/tts-status.js";

export const TITLE_COLOR = "cyan"; // page titles and section headings
export const HIGHLIGHT_COLOR = "cyan"; // the word inside its example sentences, and a typed confirmation
export const AUXILIARY_TEXT_COLOR = "#8a8a8a"; // light gray
export const GRAY_TIER_COLOR = "#777777"; // medium gray
export const TABLE_LINE_COLOR = "#5a5a5a";
export const SELECTED_TEXT_COLOR = "#c5a8ff";
export const SELECTED_ROW_COLOR = "#2a2440"; // background behind a selected row that keeps its own text colors
export const SELECTED_ROW_AUXILIARY_COLOR = "#b0b0b0"; // auxiliary text on that background
export const ACCENT_COLOR = "#b4a0ff"; // focus bars, rules, and add rows
export const FOCUS_BAR_TEXT_COLOR = "#0c0c0c"; // text on a colored bar
export const FOCUS_BAR_CARET_COLOR = "#ffffff";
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

export function tierColor({ tier, starred }: Pick<EntryRow, "tier" | "starred">): string {
  if (tier === "green" && starred) return STARRED_COLOR;
  return tier === "gray" ? GRAY_TIER_COLOR : tier === "green" ? GREEN_TIER_COLOR : tier === "yellow" ? YELLOW_TIER_COLOR : RED_TIER_COLOR;
}

/** A day's practice: none, below the goal, or enough. */
export function practiceColor(count: number, goal: number | null): string {
  return count === 0 ? GRAY_TIER_COLOR : goal !== null && count < goal ? YELLOW_TIER_COLOR : GREEN_TIER_COLOR;
}

const TTS_OFF = { text: AUXILIARY_TEXT_COLOR, bar: "#767676", barText: "#f2f2f2" };
const TTS_FAILED = { text: ERROR_COLOR, bar: "#c50f1f", barText: "#f2f2f2" };

/** A voice engine's status: its text color, and the focus bar over that engine's row. */
export const TTS_STATUS_COLORS: Record<TtsStatusState, { text: string; bar: string; barText: string }> = {
  checking: TTS_OFF,
  "not-configured": TTS_OFF,
  configured: { text: "cyan", bar: "#3a96dd", barText: FOCUS_BAR_TEXT_COLOR },
  ready: { text: SUCCESS_COLOR, bar: "#16c60c", barText: FOCUS_BAR_TEXT_COLOR },
  unreachable: TTS_FAILED,
  rejected: TTS_FAILED,
  error: { text: "yellow", bar: "#f9f1a5", barText: FOCUS_BAR_TEXT_COLOR },
};
