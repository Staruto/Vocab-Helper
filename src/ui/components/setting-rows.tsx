import React from "react";
import { Box, Text } from "ink";
import truncate from "cli-truncate";
import displayWidth from "string-width";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, DANGER_COLOR, FOCUS_BAR_TEXT_COLOR } from "../theme.js";
import { firstVisibleIndex, moreIndicator } from "../viewport.js";
import { CaretInputLine } from "./text-input.js";

/** Width of a settings table, which its focus bar fills. */
export const SETTING_TABLE_WIDTH = 58;
const WIDE_TERMINAL = 76;
const SHORT_TERMINAL = 20;

export function padCell(text: string, width: number, position: "end" | "middle" = "end"): string {
  const clipped = truncate(text, Math.max(0, width), { position });
  return `${clipped}${" ".repeat(Math.max(0, width - displayWidth(clipped)))}`;
}

export type SettingCell = { text: string; color?: string };

/** Text before a row's name; the focused row is marked. */
export function rowMarker(focused: boolean): string { return focused ? "  > " : "    "; }

/** One line of a settings list. The focused row is a bar at least `width` wide, so its cells drop their own colors. */
export function SettingRow({ cells, focused = false, danger, width }: { cells: SettingCell[]; focused?: boolean; danger?: boolean; width: number }): JSX.Element {
  if (!focused) return <Text wrap="truncate-end">{cells.map((cell, index) => <Text key={index} color={cell.color}>{cell.text}</Text>)}</Text>;
  const text = cells.map((cell) => cell.text).join("");
  return <Text wrap="truncate-end" inverse color={danger ? DANGER_COLOR : ACCENT_COLOR} backgroundColor={FOCUS_BAR_TEXT_COLOR}>
    {text}{" ".repeat(Math.max(0, width - displayWidth(text)))}
  </Text>;
}

/** The focused row while its text is edited in place; the columns after it stay put. */
export function SettingEditRow({ before = "", value, onChange, inputWidth, after = "", width, inputKey }: { before?: string; value: string; onChange: (value: string) => void; inputWidth: number; after?: string; width: number; inputKey: string }): JSX.Element {
  const start = rowMarker(true) + before;
  // Direct colors instead of inverse, which would also swap the caret's colors.
  return <Text wrap="truncate-end" color={FOCUS_BAR_TEXT_COLOR} backgroundColor={ACCENT_COLOR}>
    {start}<CaretInputLine value={value} onChange={onChange} width={inputWidth} inputKey={inputKey} caretColor="#ffffff" />{after}
    {" ".repeat(Math.max(0, width - displayWidth(start) - inputWidth - displayWidth(after)))}
  </Text>;
}

/** A key hint, optionally with a shorter form for narrow terminals. */
export type KeyHint = string | readonly [full: string, short: string];

function packHints(hints: string[], width: number, separator: string): string[] {
  const lines: string[] = [];
  for (const hint of hints) {
    const joined = lines.length ? `${lines[lines.length - 1]}${separator}${hint}` : hint;
    if (lines.length && displayWidth(joined) <= width) lines[lines.length - 1] = joined;
    else lines.push(hint);
  }
  return lines;
}

/** Shortens hints from the left until they fit, then gives up the first one, which is always plain navigation. */
export function hintLines(hints: readonly KeyHint[], width: number, maxRows = 1, separator = " | "): string[] {
  const wording = (shortened: number) => hints.map((hint, index) => typeof hint === "string" ? hint : hint[index < shortened ? 1 : 0]);
  for (let shortened = 0; shortened <= hints.length; shortened++) {
    const lines = packHints(wording(shortened), width, separator);
    if (lines.length <= maxRows) return lines;
  }
  return packHints(wording(hints.length).slice(1), width, separator).slice(0, maxRows);
}

export function SettingFooter({ hints, width, rows = 1 }: { hints: readonly KeyHint[]; width: number; rows?: number }): JSX.Element {
  const lines = hintLines(hints, width - 2, rows);
  return <>{Array.from({ length: rows }, (_, index) => <Text key={index} color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{`  ${lines[index] ?? ""}`}</Text>)}</>;
}

export type SettingLine = { id: string; focused?: boolean; element: JSX.Element } | { id: string; spacer: true };

type SettingListProps = {
  header?: string;
  /** Spacers separate groups, and are left out when the list would not fit with them. */
  lines: SettingLine[];
  detail: string;
  /** Shows the detail as an error or a warning. */
  danger?: boolean;
  hints: readonly KeyHint[];
  footerRows?: number;
  width: number;
  height: number;
  /** Rows available for the whole list, including its detail area and footer. */
  maxRows: number;
};

/** A settings page body: a list that scrolls to the focused line, a detail area about it, and the key hints. */
export function SettingList({ header, lines, detail, danger = false, hints, footerRows = 1, width, height, maxRows }: SettingListProps): JSX.Element {
  const oneLine = displayWidth(detail) <= width - 2 || height < SHORT_TERMINAL;
  const detailRows = width >= WIDE_TERMINAL && oneLine ? 1 : 2;
  const viewport = Math.max(1, maxRows - (header ? 1 : 0) - 1 - detailRows - footerRows);
  const spacious = lines.length + (header ? 1 : 0) <= viewport;
  const shown = spacious ? lines : lines.filter((line) => !("spacer" in line));
  const first = firstVisibleIndex(shown.length, Math.max(0, shown.findIndex((line) => "focused" in line && line.focused)), viewport);
  return <Box flexDirection="column">
    {header ? <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{header}</Text> : null}
    {header && spacious ? <Text>{" "}</Text> : null}
    {shown.slice(first, first + viewport).map((line) => <React.Fragment key={line.id}>{"spacer" in line ? <Text>{" "}</Text> : line.element}</React.Fragment>)}
    <Text color={AUXILIARY_TEXT_COLOR}>{`  ${moreIndicator(first, viewport, shown.length).trim()}`}</Text>
    <Box height={detailRows} paddingLeft={2} overflow="hidden"><Text color={danger ? DANGER_COLOR : undefined}>{detail || " "}</Text></Box>
    <SettingFooter hints={hints} width={width} rows={footerRows} />
  </Box>;
}
