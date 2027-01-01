import React from "react";
import { Box, Text } from "ink";
import { displayWidth } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, DANGER_COLOR, DANGER_ROW_COLOR, SELECTED_ROW_AUXILIARY_COLOR, SELECTED_ROW_COLOR, SELECTED_TEXT_COLOR, selectedRowTextColor } from "../theme.js";
import { firstVisibleIndex, moreIndicator } from "../viewport.js";
import { HintBar, type KeyHint } from "./hint-bar.js";
import { CaretInputLine } from "./text-input.js";

/** Width of a settings table, which the background of its focused row fills. */
export const SETTING_TABLE_WIDTH = 58;
const WIDE_TERMINAL = 76;
const SHORT_TERMINAL = 20;

export type SettingCell = { text: string; color?: string };

/** Text before a row's name; the focused row is marked. */
export function rowMarker(focused: boolean): string { return focused ? "  > " : "    "; }

/** One line of a settings list. The first cell holds the marker and the row's name, which stands out in the focused row. */
export function SettingRow({ cells, focused = false, danger, width }: { cells: SettingCell[]; focused?: boolean; danger?: boolean; width: number }): JSX.Element {
  if (!focused) return <Text wrap="truncate-end">{cells.map((cell, index) => <Text key={index} color={cell.color}>{cell.text}</Text>)}</Text>;
  const text = cells.map((cell) => cell.text).join("");
  const nameColor = danger ? DANGER_COLOR : SELECTED_TEXT_COLOR;
  return <Text wrap="truncate-end" backgroundColor={danger ? DANGER_ROW_COLOR : SELECTED_ROW_COLOR}>
    {cells.map((cell, index) => <Text key={index} bold={index === 0} color={index === 0 ? nameColor : selectedRowTextColor(cell.color)}>{cell.text}</Text>)}{" ".repeat(Math.max(0, width - displayWidth(text)))}
  </Text>;
}

/** The focused row while its text is edited in place; the columns after it stay put. */
export function SettingEditRow({ before = "", value, onChange, placeholder, inputWidth, after = "", width, inputKey }: { before?: string; value: string; onChange: (value: string) => void; placeholder?: string; inputWidth: number; after?: string; width: number; inputKey: string }): JSX.Element {
  const start = rowMarker(true) + before;
  return <Text wrap="truncate-end" backgroundColor={SELECTED_ROW_COLOR}>
    <Text bold color={SELECTED_TEXT_COLOR}>{start}</Text><CaretInputLine value={value} onChange={onChange} placeholder={placeholder} width={inputWidth} inputKey={inputKey} /><Text color={SELECTED_ROW_AUXILIARY_COLOR}>{after}</Text>
    {" ".repeat(Math.max(0, width - displayWidth(start) - inputWidth - displayWidth(after)))}
  </Text>;
}

export type SettingLine = { id: string; focused?: boolean; element: JSX.Element } | { id: string; spacer: true };

/** Lines that scroll to the focused one, with a row below them that tells if there are more. */
export function SettingLines({ lines, viewport, spacious = lines.length <= viewport, indent = 2 }: { lines: SettingLine[]; viewport: number; /** Whether the spacers fit. */ spacious?: boolean; indent?: number }): JSX.Element {
  const shown = spacious ? lines : lines.filter((line) => !("spacer" in line));
  const first = firstVisibleIndex(shown.length, Math.max(0, shown.findIndex((line) => "focused" in line && line.focused)), viewport);
  return <>
    {shown.slice(first, first + viewport).map((line) => <React.Fragment key={line.id}>{"spacer" in line ? <Text>{" "}</Text> : line.element}</React.Fragment>)}
    <Text color={AUXILIARY_TEXT_COLOR}>{" ".repeat(indent)}{moreIndicator(first, viewport, shown.length).trim()}</Text>
  </>;
}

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
  return <Box flexDirection="column">
    {header ? <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{header}</Text> : null}
    {header && spacious ? <Text>{" "}</Text> : null}
    <SettingLines lines={lines} viewport={viewport} spacious={spacious} />
    <Box height={detailRows} paddingLeft={2} overflow="hidden"><Text color={danger ? DANGER_COLOR : undefined}>{detail || " "}</Text></Box>
    <HintBar hints={hints} width={width} indent={2} rows={footerRows} />
  </Box>;
}
