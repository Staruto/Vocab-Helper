import { useEffect, useMemo, useRef, useState } from "react";
import { Text, useStdin } from "ink";
import { editTextArea, layoutTextArea, nextBlankField, textAreaActions, textAreaCursorRow, textAreaLineStart, type TextAreaState } from "../text-area-model.js";
import { splitGraphemes } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR } from "../theme.js";
import { firstVisibleIndex } from "../viewport.js";

const CTRL_T = "\x14"; const CTRL_U = "\x15";
const MIN_NUMBER_WIDTH = 3;
/** A terminal may deliver a paste in pieces. They follow each other faster than keys do. */
const PASTE_GAP_MS = 50;

/** How a line looks: the length of the field name it starts with, and the color of its number, which also gets a `*`. */
export type TextAreaLineStyle = { nameLength?: number; markColor?: string };

type TextAreaProps = {
  value: string;
  /** Called when the text changes, and when only the caret moves. */
  onChange: (value: string, cursor: number) => void;
  width: number;
  rows: number;
  focus: boolean;
  /** Line to start on, counted from zero. Without one, the caret starts at `initialCursor`, or else at the end. */
  initialLine?: number;
  initialCursor?: number;
  /** What Ctrl+T does to the text. */
  addFields: (state: TextAreaState) => TextAreaState;
  /** Decides where pasted text goes. It gets the text from before the paste, and null inserts at the caret. */
  paste?: (before: TextAreaState, pasted: string) => TextAreaState | null;
  /** Takes over Enter by returning what to do instead. */
  onEnter?: (state: TextAreaState) => (() => void) | null;
  lineStyle?: (line: string, number: number) => TextAreaLineStyle;
  /** Shown under the caret while there is no text. */
  placeholder: string[];
  /** Up was pressed on the first row. */
  onLeaveTop?: () => void;
};

/** A multi-line editor with line numbers, which accepts pastes of any size. */
export function TextArea({ value, onChange, width, rows: height, focus, initialLine, initialCursor, addFields, paste, onEnter, lineStyle, placeholder, onLeaveTop }: TextAreaProps): JSX.Element {
  const { internal_eventEmitter: inputEvents } = useStdin();
  const [cursor, setCursor] = useState(() => initialLine === undefined ? initialCursor ?? value.length : textAreaLineStart(value, initialLine));
  // Pieces of a paste can arrive before React renders the previous one.
  const current = useRef({ text: value, cursor });
  const column = useRef<number | undefined>(undefined);
  const afterReturn = useRef(false);
  /** The text being inserted, with what was there before its first piece. */
  const insertion = useRef<{ before: TextAreaState; text: string; at: number } | null>(null);
  const numberWidth = Math.max(MIN_NUMBER_WIDTH, String(value.split("\n").length).length);
  // The caret needs a cell after the last character.
  const textWidth = Math.max(2, width - numberWidth - 5);

  useEffect(() => {
    if (!focus) return;
    const handleInput = (data: Buffer | string): void => {
      const input = data.toString();
      const before = current.current;
      let next = before;
      const earlier = insertion.current && performance.now() - insertion.current.at < PASTE_GAP_MS ? insertion.current : null;
      insertion.current = null;
      const instead = input === "\r" && !earlier ? onEnter?.(before) : null;
      if (instead) { queueMicrotask(instead); return; } // After every listener has seen this key, so that it does nothing on what opens.
      if (input === CTRL_T || input === CTRL_U) {
        next = input === CTRL_T ? addFields(before) : { text: "", cursor: 0 };
        column.current = undefined;
      } else {
        const actions = textAreaActions(input, afterReturn.current);
        afterReturn.current = input.endsWith("\r");
        if (actions.every((action) => action.kind === "insert")) {
          insertion.current = { before: earlier?.before ?? before, text: (earlier?.text ?? "") + actions.map((action) => action.text).join(""), at: 0 };
        }
        const field = input === "\r" && !earlier ? nextBlankField(before) : null;
        const pasted = insertion.current && paste?.(insertion.current.before, insertion.current.text);
        if (field !== null) { next = { text: before.text, cursor: field }; column.current = undefined; }
        else if (pasted) { next = pasted; column.current = undefined; }
        else if (paste && earlier && insertion.current) {
          // An earlier piece may have gone elsewhere, so insert everything again.
          const { before: start, text } = insertion.current;
          next = { text: start.text.slice(0, start.cursor) + text + start.text.slice(start.cursor), cursor: start.cursor + text.length };
          column.current = undefined;
        }
        else for (const action of actions) {
          if (onLeaveTop && action.kind === "move" && action.move === "up" && textAreaCursorRow(layoutTextArea(next.text, textWidth), next.cursor) === 0) { onLeaveTop(); break; }
          const edited = editTextArea(next, action, textWidth, Math.max(1, height - 1), column.current);
          next = { text: edited.text, cursor: edited.cursor };
          column.current = edited.column;
        }
      }
      if (next.text !== before.text || next.cursor !== before.cursor) {
        current.current = next;
        setCursor(next.cursor);
        onChange(next.text, next.cursor);
      }
      // Drawing takes longer than the gap between two pieces, so the clock starts after it.
      if (insertion.current) insertion.current.at = performance.now();
    };
    inputEvents.on("input", handleInput);
    return () => { inputEvents.removeListener("input", handleInput); };
  });

  const rows = useMemo(() => layoutTextArea(value, textWidth), [value, textWidth]);
  const caretRow = textAreaCursorRow(rows, Math.min(cursor, value.length));
  const first = firstVisibleIndex(rows.length, caretRow, height) || 0;
  return <>{Array.from({ length: height }, (_, index) => {
    const position = Math.max(0, first) + index;
    const row = rows[position];
    if (!row) return <Text key={index} color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{value ? " " : `${" ".repeat(numberWidth + 4)}${placeholder[index - 1] ?? ""}`}</Text>;
    const lineStart = textAreaLineStart(value, row.line);
    const { nameLength = 0, markColor } = lineStyle?.(value.slice(lineStart).split("\n", 1)[0], row.line + 1) ?? {};
    const number = <Text color={markColor ?? AUXILIARY_TEXT_COLOR}>{`  ${row.first ? String(row.line + 1).padStart(numberWidth) : " ".repeat(numberWidth)}${row.first && markColor ? "*" : " "} `}</Text>;
    const nameEnd = Math.max(row.start, Math.min(row.end, lineStart + nameLength));
    const part = (start: number, end: number) => <>
      <Text color={AUXILIARY_TEXT_COLOR}>{value.slice(start, Math.min(end, nameEnd))}</Text>{value.slice(Math.max(start, nameEnd), end)}
    </>;
    if (!focus || position !== caretRow) return <Text key={index} wrap="truncate-end">{number}{part(row.start, row.end)}</Text>;
    const under = splitGraphemes(value.slice(cursor, row.end))[0] ?? "";
    return <Text key={index} wrap="truncate-end">{number}{part(row.start, cursor)}<Text color="black" backgroundColor="white">{under || " "}</Text>{part(cursor + under.length, row.end)}</Text>;
  })}</>;
}
