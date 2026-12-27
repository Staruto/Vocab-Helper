import { useEffect, useMemo, useState } from "react";
import { Box, Text, useInput, useStdout } from "ink";
import { WorkbookRow } from "../../data/db.js";
import { buildWorkbookMenuLines } from "../display/workbook-display.js";
import { padLine, centerLine, sliceToWidth, displayWidth, rightLine } from "../text-layout.js";
import { TITLE } from "../title.js";
import { AUXILIARY_TEXT_COLOR, SELECTED_TEXT_COLOR } from "../theme.js";

const WORKBOOK_MENU_HINT = "↑↓ select | Enter open | Ctrl+E edit | Del delete | Esc exit";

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
  const { stdout } = useStdout();
  const [width, setWidth] = useState(() => stdout?.columns ?? 80);

  useEffect(() => {
    if (!stdout) {
      return;
    }

    const onResize = () => {
      setWidth(stdout.columns ?? 80);
    };

    stdout.on("resize", onResize);
    return () => {
      stdout.off("resize", onResize);
    };
  }, [stdout]);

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
      <Text color={AUXILIARY_TEXT_COLOR}>{padLine("Select a workbook.", width)}</Text>
      <Text>{padLine("", width)}</Text>
      <Text>{displayRows.border}</Text>
      <Text>{displayRows.header}</Text>
      <Text>{displayRows.border}</Text>
      {displayRows.rows.map((row, index) => {
        const color = row.selected ? SELECTED_TEXT_COLOR : "white";
        const beforeProgress = sliceToWidth(row.beforeProgress, width);
        const progress = sliceToWidth(row.progress, Math.max(0, width - displayWidth(beforeProgress)));
        const afterProgress = sliceToWidth(row.afterProgress, Math.max(0, width - displayWidth(beforeProgress) - displayWidth(progress)));
        return (
          <Text key={`${index}-${row.line}`} color={color}>
            {beforeProgress}<Text color={row.progressColor}>{progress}</Text>{afterProgress}
          </Text>
        );
      })}
      <Text>{displayRows.border}</Text>
      <Box width={width} borderStyle="single" borderColor={selectedIndex === workbooks.length ? SELECTED_TEXT_COLOR : AUXILIARY_TEXT_COLOR} justifyContent="center">
        <Text color={selectedIndex === workbooks.length ? SELECTED_TEXT_COLOR : AUXILIARY_TEXT_COLOR}>
          {centerLine("+ Create new workbook", Math.max(0, width - 2))}
        </Text>
      </Box>
      <Text>{padLine("", width)}</Text>
      <Text color={AUXILIARY_TEXT_COLOR}>{rightLine(WORKBOOK_MENU_HINT, width)}</Text>
      <Text>{padLine("", width)}</Text>
      <Text color={AUXILIARY_TEXT_COLOR}>
        {padLine(
          selectedIndex < workbooks.length
            ? `Selected: ${workbooks[selectedIndex].name}`
            : "Create new workbook.",
          width,
        )}
      </Text>
    </Box>
  );
}
