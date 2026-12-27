import { EntryRow } from "../data/db.js";

export const AUXILIARY_TEXT_COLOR = "#8a8a8a"; // light gray
export const GRAY_TIER_COLOR = "#777777"; // medium gray
export const SELECTED_TEXT_COLOR = "#c5a8ff";
export const TAG_BADGE_COLOR = "#5fd7d7";
export const YELLOW_TIER_COLOR = "#e5c65f";

export function tierColor(tier: EntryRow["tier"]): string {
  return tier === "gray" ? GRAY_TIER_COLOR : tier === "green" ? "green" : tier === "yellow" ? YELLOW_TIER_COLOR : "red";
}
