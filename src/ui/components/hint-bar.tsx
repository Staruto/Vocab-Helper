import { Text } from "ink";
import { displayWidth } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR } from "../theme.js";

export const HINT_SEPARATOR = " · ";

/** A key and what it does, such as "Enter open", optionally with a shorter form for narrow terminals. */
export type KeyHint = string | readonly [full: string, short: string];

function packHints(hints: string[], width: number): string[] {
  const lines: string[] = [];
  for (const hint of hints) {
    const joined = lines.length ? `${lines[lines.length - 1]}${HINT_SEPARATOR}${hint}` : hint;
    if (lines.length && displayWidth(joined) <= width) lines[lines.length - 1] = joined;
    else lines.push(hint);
  }
  return lines;
}

/**
 * Shortens hints from the left until they fit. If they still do not, gives up the first one, which is always plain navigation,
 * and then the ones before the last. The last one always stays, since it is usually the way out.
 */
export function hintLines(hints: readonly KeyHint[], width: number, maxRows = 1): string[] {
  const wording = (shortened: number) => hints.map((hint, index) => typeof hint === "string" ? hint : hint[index < shortened ? 1 : 0]);
  for (let shortened = 0; shortened <= hints.length; shortened++) {
    const lines = packHints(wording(shortened), width);
    if (lines.length <= maxRows) return lines;
  }
  const last = wording(hints.length).slice(-1);
  for (let end = hints.length - 1; end > 1; end--) {
    const lines = packHints([...wording(hints.length).slice(1, end), ...last], width);
    if (lines.length <= maxRows) return lines;
  }
  return last;
}

/** The keys that work right now. Every page shows them with this bar, lined up with its content, and always in `rows` rows. */
export function HintBar({ hints, width, indent = 0, rows = 1 }: { hints: readonly KeyHint[]; width: number; indent?: number; rows?: number }): JSX.Element {
  const lines = hintLines(hints, width - indent, rows);
  return <>{Array.from({ length: rows }, (_, index) => <Text key={index} color={AUXILIARY_TEXT_COLOR} italic wrap="truncate-end">{`${" ".repeat(indent)}${lines[index] ?? ""}` || " "}</Text>)}</>;
}
