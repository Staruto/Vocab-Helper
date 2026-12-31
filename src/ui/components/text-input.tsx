import React, { useEffect, useRef, useState } from "react";
import { Text, useStdin } from "ink";
import { displayWidth, graphemeWidth, sliceToWidth, splitGraphemes } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, SELECTED_ROW_COLOR, SELECTED_TEXT_COLOR } from "../theme.js";

export type TextEditState = {
  value: string;
  cursor: number;
};

export type TextEditAction =
  | { kind: "left" }
  | { kind: "right" }
  | { kind: "backspace" }
  | { kind: "delete" }
  | { kind: "insert"; text: string };

export function editText(state: TextEditState, action: TextEditAction): TextEditState {
  const graphemes = splitGraphemes(state.value);
  const cursor = Math.max(0, Math.min(state.cursor, graphemes.length));

  if (action.kind === "left") return { value: state.value, cursor: Math.max(0, cursor - 1) };
  if (action.kind === "right") return { value: state.value, cursor: Math.min(graphemes.length, cursor + 1) };
  if (action.kind === "backspace") {
    if (cursor === 0) return { value: state.value, cursor };
    graphemes.splice(cursor - 1, 1);
    return { value: graphemes.join(""), cursor: cursor - 1 };
  }
  if (action.kind === "delete") {
    if (cursor === graphemes.length) return { value: state.value, cursor };
    graphemes.splice(cursor, 1);
    return { value: graphemes.join(""), cursor };
  }

  const inserted = splitGraphemes(action.text);
  graphemes.splice(cursor, 0, ...inserted);
  return { value: graphemes.join(""), cursor: cursor + inserted.length };
}

type InputLineSegments = {
  prefix: string;
  before: string;
  cursorCell: string;
  after: string;
  padding: string;
};

export function buildInputSegments(prefix: string, value: string, cursorPosition: number, width: number): InputLineSegments {
  if (width <= 0) return { prefix: "", before: "", cursorCell: "", after: "", padding: "" };

  const fittedPrefix = sliceToWidth(prefix, Math.max(0, width - 1));
  const prefixWidth = displayWidth(fittedPrefix);
  const viewportWidth = Math.max(1, width - prefixWidth);
  const graphemes = splitGraphemes(value);
  const cursor = Math.max(0, Math.min(cursorPosition, graphemes.length));
  const cursorGrapheme = graphemes[cursor] ?? " ";
  const cursorWidth = Math.max(1, graphemeWidth(cursorGrapheme));
  const textWidth = Math.max(0, viewportWidth - cursorWidth);

  const before: string[] = [];
  let used = 0;
  for (let index = cursor - 1; index >= 0; index--) {
    const nextWidth = graphemeWidth(graphemes[index]);
    if (used + nextWidth > textWidth) break;
    before.unshift(graphemes[index]);
    used += nextWidth;
  }

  const after: string[] = [];
  for (let index = cursor + 1; index < graphemes.length; index++) {
    const nextWidth = graphemeWidth(graphemes[index]);
    if (used + nextWidth > textWidth) break;
    after.push(graphemes[index]);
    used += nextWidth;
  }

  return {
    prefix: fittedPrefix,
    before: before.join(""),
    cursorCell: cursorGrapheme,
    after: after.join(""),
    padding: " ".repeat(Math.max(0, viewportWidth - used - cursorWidth)),
  };
}

export function buildInputLine(prefix: string, value: string, cursorPosition: number, width: number): string {
  const segments = buildInputSegments(prefix, value, cursorPosition, width);
  return `${segments.prefix}${segments.before}${segments.cursorCell}${segments.after}${segments.padding}`;
}

export function textActionFromRawInput(data: Buffer | string): TextEditAction | null {
  const input = data.toString();
  if (input === "\b" || input === "\x7f" || input === "\x1b\b" || input === "\x1b\x7f") return { kind: "backspace" };
  if (/^\x1b(?:\[3[~$^]|\[\[?3~)$/.test(input)) return { kind: "delete" };
  if (/^\x1b(?:\[D|OD|\[1;\d+D)$/.test(input)) return { kind: "left" };
  if (/^\x1b(?:\[C|OC|\[1;\d+C)$/.test(input)) return { kind: "right" };
  if (!input || /[\x00-\x1f\x7f]/.test(input)) return null;
  return { kind: "insert", text: input };
}

/** Ink reports Backspace as Delete on most terminals. The returned check, called while handling a key, tells whether it really was Delete. */
export function useDeleteKeyCheck(): () => boolean {
  const { internal_eventEmitter: inputEvents } = useStdin();
  const lastInput = useRef<Buffer | string>("");
  useEffect(() => {
    const remember = (data: Buffer | string): void => { lastInput.current = data; };
    // First in line, so the key is known before any useInput handler runs.
    inputEvents?.prependListener("input", remember);
    return () => { inputEvents?.removeListener("input", remember); };
  }, [inputEvents]);
  return () => textActionFromRawInput(lastInput.current)?.kind === "delete";
}

type CaretInputLineProps = {
  value: string;
  onChange: (value: string) => void;
  prefix?: string;
  /** Dim text shown while the value is empty. The caret sits on its first letter, so focusing moves nothing. */
  placeholder?: string;
  width: number;
  color?: string;
  /** Draws the line as the selected row of a list, with the prefix as its name. */
  selectedRow?: boolean;
  focus?: boolean;
  inputKey?: string;
};

export function CaretInputLine({ value, onChange, prefix = "", placeholder = "", width, color, selectedRow = false, focus = true, inputKey = "default" }: CaretInputLineProps): JSX.Element {
  const { internal_eventEmitter: inputEvents } = useStdin();
  const [cursor, setCursor] = useState(() => splitGraphemes(value).length);
  const lastEmittedValue = useRef(value);
  const valueRef = useRef(value);
  const cursorRef = useRef(cursor);

  useEffect(() => {
    const nextCursor = splitGraphemes(value).length;
    valueRef.current = value;
    cursorRef.current = nextCursor;
    setCursor(nextCursor);
    lastEmittedValue.current = value;
  }, [inputKey]);

  useEffect(() => {
    valueRef.current = value;
    if (value === lastEmittedValue.current) return;
    const nextCursor = splitGraphemes(value).length;
    cursorRef.current = nextCursor;
    setCursor(nextCursor);
    lastEmittedValue.current = value;
  }, [value]);

  useEffect(() => {
    if (!focus) return;
    const handleInput = (data: Buffer | string): void => {
      const action = textActionFromRawInput(data);
      if (!action) return;
      const next = editText({ value: valueRef.current, cursor: cursorRef.current }, action);
      valueRef.current = next.value;
      cursorRef.current = next.cursor;
      setCursor(next.cursor);
      if (next.value !== lastEmittedValue.current) {
        lastEmittedValue.current = next.value;
        onChange(next.value);
      }
    };
    inputEvents.on("input", handleInput);
    return () => { inputEvents.removeListener("input", handleInput); };
  }, [focus, inputEvents, onChange]);

  const showPlaceholder = !value && placeholder !== "";
  const segments = showPlaceholder ? buildInputSegments(prefix, placeholder, 0, width) : buildInputSegments(prefix, value, cursor, width);
  const caretCell = focus ? <Text color="black" backgroundColor="white">{segments.cursorCell}</Text> : segments.cursorCell;
  return <Text color={color} backgroundColor={selectedRow ? SELECTED_ROW_COLOR : undefined}><Text bold={selectedRow} color={selectedRow ? SELECTED_TEXT_COLOR : undefined}>{segments.prefix}</Text><Text color={showPlaceholder ? AUXILIARY_TEXT_COLOR : undefined}>{segments.before}{caretCell}{segments.after}</Text>{segments.padding}</Text>;
}
