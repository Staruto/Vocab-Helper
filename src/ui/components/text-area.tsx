import { useEffect, useMemo, useRef, useState } from "react";
import { Text, useStdin } from "ink";
import { editTextArea, insertRecord, layoutTextArea, nextBlankField, textAreaActions, textAreaCursorRow, textAreaLineStart } from "../text-area-model.js";
import { splitGraphemes } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR } from "../theme.js";
import { firstVisibleIndex } from "../viewport.js";

const CTRL_T = "\x14"; const CTRL_U = "\x15";
const MIN_NUMBER_WIDTH = 3;

type TextAreaProps = {
  value: string;
  onChange: (value: string) => void;
  width: number;
  rows: number;
  focus: boolean;
  /** Line to start on, counted from zero. Without one, the caret starts at the end. */
  initialLine?: number;
  /** Text that Ctrl+T adds as a new record. */
  recordTemplate: string;
  /** Shown under the caret while there is no text. */
  placeholder: string[];
  /** Up was pressed on the first row. */
  onLeaveTop: () => void;
};

/** A multi-line editor with line numbers, which accepts pastes of any size. */
export function TextArea({ value, onChange, width, rows: height, focus, initialLine, recordTemplate, placeholder, onLeaveTop }: TextAreaProps): JSX.Element {
  const { internal_eventEmitter: inputEvents } = useStdin();
  const [cursor, setCursor] = useState(() => initialLine === undefined ? value.length : textAreaLineStart(value, initialLine));
  // Pieces of a paste can arrive before React renders the previous one.
  const current = useRef({ text: value, cursor });
  const column = useRef<number | undefined>(undefined);
  const afterReturn = useRef(false);
  const numberWidth = Math.max(MIN_NUMBER_WIDTH, String(value.split("\n").length).length);
  // The caret needs a cell after the last character.
  const textWidth = Math.max(2, width - numberWidth - 5);

  useEffect(() => {
    if (!focus) return;
    const handleInput = (data: Buffer | string): void => {
      const input = data.toString();
      const before = current.current;
      let next = before;
      if (input === CTRL_T || input === CTRL_U) {
        next = input === CTRL_T ? insertRecord(before, recordTemplate) : { text: "", cursor: 0 };
        column.current = undefined;
      } else {
        const actions = textAreaActions(input, afterReturn.current);
        afterReturn.current = input.endsWith("\r");
        const field = input === "\r" ? nextBlankField(before) : null;
        if (field !== null) { next = { text: before.text, cursor: field }; column.current = undefined; }
        else for (const action of actions) {
          if (action.kind === "move" && action.move === "up" && textAreaCursorRow(layoutTextArea(next.text, textWidth), next.cursor) === 0) { onLeaveTop(); break; }
          const edited = editTextArea(next, action, textWidth, Math.max(1, height - 1), column.current);
          next = { text: edited.text, cursor: edited.cursor };
          column.current = edited.column;
        }
      }
      if (next.text === before.text && next.cursor === before.cursor) return;
      current.current = next;
      setCursor(next.cursor);
      if (next.text !== before.text) onChange(next.text);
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
    const number = <Text color={AUXILIARY_TEXT_COLOR}>{`  ${row.first ? String(row.line + 1).padStart(numberWidth) : " ".repeat(numberWidth)}  `}</Text>;
    const text = value.slice(row.start, row.end);
    if (!focus || position !== caretRow) return <Text key={index} wrap="truncate-end">{number}{text}</Text>;
    const caret = cursor - row.start;
    const under = splitGraphemes(text.slice(caret))[0] ?? "";
    return <Text key={index} wrap="truncate-end">{number}{text.slice(0, caret)}<Text color="black" backgroundColor="white">{under || " "}</Text>{text.slice(caret + under.length)}</Text>;
  })}</>;
}
