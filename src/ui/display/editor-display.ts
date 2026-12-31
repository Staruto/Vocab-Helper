import type { DetailDraft } from "../../state/detail-editor.js";
import { usableRows } from "../viewport.js";
import { plural } from "./import-display.js";

const TALL_TERMINAL = 30;
const WIDE_TERMINAL = 110;
const DIVIDER_WIDTH = 5;

/** The text takes the whole width, or shares it with a preview of the word where both fit. */
export function editorLayout(terminalRows: number, width: number): { spacious: boolean; textRows: number; textWidth: number; dividerWidth: number; previewWidth: number } {
  const spacious = terminalRows >= TALL_TERMINAL;
  const textRows = Math.max(1, usableRows(terminalRows) - 4 - (spacious ? 3 : 0));
  if (width < WIDE_TERMINAL) return { spacious, textRows, textWidth: width, dividerWidth: 0, previewWidth: 0 };
  const textWidth = Math.floor((width - DIVIDER_WIDTH) / 2);
  return { spacious, textRows, textWidth, dividerWidth: DIVIDER_WIDTH, previewWidth: width - DIVIDER_WIDTH - textWidth };
}

/** What saving the draft does to a saved word: the fields that lose their value, and the ones that get another. */
export function draftSummary({ changed, cleared }: Pick<DetailDraft, "changed" | "cleared">, isNew: boolean): { cleared: string; changed: string } {
  const sentence = (verb: string, names: string[]) => names.length ? `${verb} ${names.join(", ")}.` : "";
  return isNew ? { cleared: "", changed: changed.length ? `${plural(changed.length, "field")} filled in.` : "" } : { cleared: sentence("Clears", cleared), changed: sentence("Changes", changed) };
}
