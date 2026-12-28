import { graphemeWidth, splitGraphemes } from "./components/text-input.js";

/** Text over several lines, with the caret as an offset into it. */
export type TextAreaState = { text: string; cursor: number };
export type TextAreaMove = "left" | "right" | "up" | "down" | "home" | "end" | "pageUp" | "pageDown";
export type TextAreaAction = { kind: "insert"; text: string } | { kind: "backspace" } | { kind: "delete" } | { kind: "move"; move: TextAreaMove };
/** One terminal row of the text. Long lines take several, and only the first shows the line number. */
export type TextAreaRow = { line: number; start: number; end: number; first: boolean };

const LETTER_MOVES: Record<string, TextAreaMove> = { A: "up", B: "down", C: "right", D: "left", H: "home", F: "end" };
const NUMBER_KEYS: Record<string, TextAreaAction> = {
  1: { kind: "move", move: "home" }, 7: { kind: "move", move: "home" }, 4: { kind: "move", move: "end" }, 8: { kind: "move", move: "end" },
  3: { kind: "delete" }, 5: { kind: "move", move: "pageUp" }, 6: { kind: "move", move: "pageDown" },
};
const INPUT_PARTS = /\x1b\[(?:1;\d+)?([A-DHF])|\x1bO([A-DHF])|\x1b\[([1345678])(?:;\d+)?~|\x1b\[[0-?]*[ -/]*[@-~]|(\x1b?[\b\x7f])|\x1b[^\x00-\x1f]?|(\r\n?|\n)|(\t)|([^\x00-\x1f\x7f]+)/gu;

/**
 * Reads terminal input, where a paste may arrive whole or in pieces, with any kind of line break,
 * and with or without the markers of bracketed paste. `afterReturn` says that the previous piece ended between CR and LF.
 */
export function textAreaActions(input: string, afterReturn = false): TextAreaAction[] {
  const actions: TextAreaAction[] = [];
  const insert = (text: string) => {
    const last = actions[actions.length - 1];
    if (last?.kind === "insert") last.text += text;
    else actions.push({ kind: "insert", text });
  };
  const rest = afterReturn && input.startsWith("\n") ? input.slice(1) : input;
  for (const [, letter, applicationLetter, number, erase, lineBreak, tab, text] of rest.matchAll(INPUT_PARTS)) {
    if (letter || applicationLetter) actions.push({ kind: "move", move: LETTER_MOVES[letter || applicationLetter] });
    else if (number) actions.push(NUMBER_KEYS[number]);
    else if (erase) actions.push({ kind: "backspace" });
    else if (lineBreak) insert("\n");
    else if (tab) insert(" ");
    else if (text) insert(text.replace(/\uFEFF/g, ""));
  }
  return actions;
}

/** Wraps the text to rows, between words where it can. */
export function layoutTextArea(text: string, width: number): TextAreaRow[] {
  const limit = Math.max(2, width);
  const rows: TextAreaRow[] = [];
  let offset = 0;
  text.split("\n").forEach((content, line) => {
    let start = offset;
    const lineEnd = offset + content.length;
    // No character is wider than two cells, so most lines need no measuring.
    if (content.length * 2 > limit) {
      let position = offset; let used = 0; let wordStart = start;
      for (const grapheme of splitGraphemes(content)) {
        const size = graphemeWidth(grapheme);
        if (used + size > limit) {
          const end = wordStart > start + (position - start) / 2 ? wordStart : position;
          rows.push({ line, start, end, first: start === offset });
          used = splitGraphemes(text.slice(end, position)).reduce((sum, item) => sum + graphemeWidth(item), 0);
          start = end;
        }
        used += size; position += grapheme.length;
        if (grapheme === " " || size === 2) wordStart = position;
      }
    }
    rows.push({ line, start, end: lineEnd, first: start === offset });
    offset = lineEnd + 1;
  });
  return rows;
}

export function textAreaCursorRow(rows: TextAreaRow[], cursor: number): number {
  const next = rows.findIndex((row) => row.start > cursor);
  return (next < 0 ? rows.length : next) - 1;
}

/** Offset of the first character of a line, counted from zero. */
export function textAreaLineStart(text: string, line: number): number {
  let start = 0;
  for (let index = 0; index < line; index++) {
    const next = text.indexOf("\n", start);
    if (next < 0) break;
    start = next + 1;
  }
  return start;
}

const lineStartOf = (text: string, cursor: number) => cursor === 0 ? 0 : text.lastIndexOf("\n", cursor - 1) + 1;
const columnOf = (text: string, row: TextAreaRow, cursor: number) => splitGraphemes(text.slice(row.start, cursor)).reduce((sum, grapheme) => sum + graphemeWidth(grapheme), 0);

function offsetAt(text: string, rows: TextAreaRow[], index: number, column: number): number {
  const row = rows[index];
  // The end of a wrapped row is the start of the next one, so stay before its last character.
  const wraps = rows[index + 1]?.first === false;
  let offset = row.start; let used = 0;
  for (const grapheme of splitGraphemes(text.slice(row.start, row.end))) {
    const size = graphemeWidth(grapheme);
    if (used + size > column || (wraps && offset + grapheme.length >= row.end)) break;
    used += size; offset += grapheme.length;
  }
  return offset;
}

function previousOffset(text: string, cursor: number): number {
  if (cursor === 0) return 0;
  const lineStart = lineStartOf(text, cursor);
  return lineStart === cursor ? cursor - 1 : cursor - splitGraphemes(text.slice(lineStart, cursor)).at(-1)!.length;
}

function nextOffset(text: string, cursor: number): number {
  if (cursor >= text.length) return text.length;
  if (text[cursor] === "\n") return cursor + 1;
  const lineEnd = text.indexOf("\n", cursor);
  return cursor + splitGraphemes(text.slice(cursor, lineEnd < 0 ? undefined : lineEnd))[0].length;
}

/** `column` is where Up and Down aim, so that passing a short line does not lose the position. */
export function editTextArea(state: TextAreaState, action: TextAreaAction, width: number, page: number, column?: number): TextAreaState & { column?: number } {
  const { text, cursor } = state;
  const replace = (start: number, end: number, inserted = "") => ({ text: text.slice(0, start) + inserted + text.slice(end), cursor: start + inserted.length });
  if (action.kind === "insert") return replace(cursor, cursor, action.text);
  if (action.kind === "backspace") return replace(previousOffset(text, cursor), cursor);
  if (action.kind === "delete") return replace(cursor, nextOffset(text, cursor));
  if (action.move === "left") return { text, cursor: previousOffset(text, cursor) };
  if (action.move === "right") return { text, cursor: nextOffset(text, cursor) };
  if (action.move === "home") return { text, cursor: lineStartOf(text, cursor) };
  if (action.move === "end") { const end = text.indexOf("\n", cursor); return { text, cursor: end < 0 ? text.length : end }; }
  const rows = layoutTextArea(text, width);
  const current = textAreaCursorRow(rows, cursor);
  const delta = { up: -1, down: 1, pageUp: -page, pageDown: page }[action.move];
  const target = Math.max(0, Math.min(rows.length - 1, current + delta));
  const aim = column ?? columnOf(text, rows[current], cursor);
  return target === current ? { text, cursor, column: aim } : { text, cursor: offsetAt(text, rows, target, aim), column: aim };
}

/** End of the next line when it is a field name still waiting for its value, which is where Enter goes from a filled one. */
export function nextBlankField({ text, cursor }: TextAreaState): number | null {
  const next = /^\n[^\n:：]+[:：][^\S\n]*(?=\n|$)/.exec(text.slice(cursor));
  return next ? cursor + next[0].length : null;
}

/** Adds a block as a record of its own after the one at the caret, and puts the caret after its first line. */
export function insertRecord({ text, cursor }: TextAreaState, block: string): TextAreaState {
  const gap = /\n[^\S\n]*(?=\n|$)/.exec(text.slice(cursor));
  const lineStart = lineStartOf(text, cursor);
  const onBlankLine = !text.slice(lineStart).split("\n", 1)[0].trim();
  const end = onBlankLine ? cursor : gap ? cursor + gap.index : text.length;
  const before = text.slice(0, end).trimEnd(); const after = text.slice(end).trimStart();
  const start = before ? `${before}\n\n` : "";
  return { text: `${start}${block}${after ? `\n\n${after}` : ""}`, cursor: start.length + block.split("\n", 1)[0].length };
}
