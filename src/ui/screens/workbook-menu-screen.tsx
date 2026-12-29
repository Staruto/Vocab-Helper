import { useMemo } from "react";
import { Box, Text, useInput } from "ink";
import { WorkbookRow } from "../../data/db.js";
import { ProgressText } from "../components/progress-text.js";
import { buildWorkbookMenuLines } from "../display/workbook-display.js";
import { padLine, centerLine, sliceToWidth, displayWidth, rightLine } from "../text-layout.js";
import { TITLE } from "../title.js";
import { AUXILIARY_TEXT_COLOR, SELECTED_TEXT_COLOR } from "../theme.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { firstVisibleIndex, moreIndicator, usableRows } from "../viewport.js";

const WORKBOOK_MENU_HINT = "↑↓ select | Enter open | Ctrl+E edit | Del delete | Esc exit";
const FULL_FIXED_ROWS = 14;
const COMPACT_FIXED_ROWS = 10; // Without the subtitle, blank rows, and selection summary.
const MIN_FULL_HEIGHT = 20;

export function WorkbookMenuScreen({
  workbooks,
  selectedIndex,
  onSelectedIndexChange,
  onOpenWorkbook,
  onCreateWorkbook,
  onEditWorkbook,
  onDeleteWorkbook,
  onQuit,
}: {
  workbooks: WorkbookRow[];
  selectedIndex: number;
  onSelectedIndexChange: (index: number) => void;
  onOpenWorkbook: (workbook: WorkbookRow) => void;
  onCreateWorkbook: () => void;
  onEditWorkbook: (workbook: WorkbookRow) => void;
  onDeleteWorkbook: (workbook: WorkbookRow) => void;
  onQuit: () => void;
}): JSX.Element {
  const { width, height } = useTerminalSize();
  const compact = height < MIN_FULL_HEIGHT;
  const viewport = Math.max(1, usableRows(height) - (compact ? COMPACT_FIXED_ROWS : FULL_FIXED_ROWS));
  const firstRow = firstVisibleIndex(workbooks.length, selectedIndex, viewport);

  const displayRows = useMemo(() => buildWorkbookMenuLines(workbooks, width, selectedIndex, padLine), [workbooks, selectedIndex, width]);

  useInput((input, key) => {
    if (key.ctrl && input === "c") {
      onQuit();
      return;
    }

    if (key.escape) {
      onQuit();
      return;
    }

    if (key.upArrow) {
      onSelectedIndexChange(selectedIndex <= 0 ? Math.max(0, workbooks.length) : selectedIndex - 1);
      return;
    }

    if (key.downArrow) {
      onSelectedIndexChange(selectedIndex >= Math.max(0, workbooks.length) ? 0 : selectedIndex + 1);
      return;
    }

    if (key.delete) {
      const selected = selectedIndex < workbooks.length ? workbooks[selectedIndex] : null;
      if (selected) {
        onDeleteWorkbook(selected);
      }
      return;
    }

    if (key.ctrl && input.toLowerCase() === "e") {
      const selected = selectedIndex < workbooks.length ? workbooks[selectedIndex] : null;
      if (selected) onEditWorkbook(selected);
      return;
    }

    if (key.return) {
      const selected = selectedIndex < workbooks.length ? workbooks[selectedIndex] : null;
      if (selected) {
        onOpenWorkbook(selected);
        return;
      }
      onCreateWorkbook();
    }
  });

  return (
    <Box flexDirection="column">
      <Text color="cyan" bold>
        {centerLine(TITLE, width)}
      </Text>
      {compact ? null : <>
        <Text color={AUXILIARY_TEXT_COLOR}>{padLine("Select a workbook.", width)}</Text>
        <Text>{padLine("", width)}</Text>
      </>}
      <Text wrap="truncate">{displayRows.border}</Text>
      <Text wrap="truncate">{displayRows.header}</Text>
      <Text wrap="truncate">{displayRows.border}</Text>
      {displayRows.rows.slice(firstRow, firstRow + viewport).map((row, index) => {
        const color = row.selected ? SELECTED_TEXT_COLOR : "white";
        const beforeProgress = sliceToWidth(row.beforeProgress, width);
        const progress = sliceToWidth(row.progress, Math.max(0, width - displayWidth(beforeProgress)));
        const afterProgress = sliceToWidth(row.afterProgress, Math.max(0, width - displayWidth(beforeProgress) - displayWidth(progress)));
        return (
          <Text key={`${firstRow + index}-${row.line}`} color={color}>
            {beforeProgress}<ProgressText text={progress} color={row.progressColor} />{afterProgress}
          </Text>
        );
      })}
      <Text wrap="truncate">{displayRows.border}</Text>
      <Box width={width} borderStyle="single" borderColor={selectedIndex === workbooks.length ? SELECTED_TEXT_COLOR : AUXILIARY_TEXT_COLOR} justifyContent="center">
        <Text color={selectedIndex === workbooks.length ? SELECTED_TEXT_COLOR : AUXILIARY_TEXT_COLOR}>
          {centerLine("+ Create new workbook", Math.max(0, width - 2))}
        </Text>
      </Box>
      <Text color={AUXILIARY_TEXT_COLOR}>{padLine(moreIndicator(firstRow, viewport, workbooks.length), width)}</Text>
      <Text color={AUXILIARY_TEXT_COLOR}>{rightLine(WORKBOOK_MENU_HINT, width)}</Text>
      {compact ? null : <>
        <Text>{padLine("", width)}</Text>
        <Text color={AUXILIARY_TEXT_COLOR}>
          {padLine(
            selectedIndex < workbooks.length
              ? `Selected: ${workbooks[selectedIndex].name}`
              : "Create new workbook.",
            width,
          )}
        </Text>
      </>}
    </Box>
  );
}
