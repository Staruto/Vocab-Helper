import React from "react";
import { Box, Text, useInput } from "ink";
import type { WorkbookSummary } from "../../data/db.js";
import { WorkbookPreview } from "../components/workbook-preview.js";
import { ProgressText } from "../components/progress-text.js";
import { hintLines } from "../components/setting-rows.js";
import { buildWorkbookProgress, reviewSummary, WORKBOOK_MENU_WIDTH, workbookDetail, workbookMenuLayout, workbookPreviewLayout } from "../display/workbook-display.js";
import { centerLine, displayWidth, padLine, truncate } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, SELECTED_ROW_AUXILIARY_COLOR, SELECTED_ROW_COLOR, SELECTED_TEXT_COLOR, TABLE_LINE_COLOR } from "../theme.js";
import { TITLE } from "../title.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { firstVisibleIndex, moreIndicator } from "../viewport.js";

const MIN_NAME_WIDTH = 16;
const WORKBOOK_HINTS = ["↑↓ choose", "Enter open", "Space preview", "Ctrl+E edit", "Del delete", "Esc exit"];
const CREATE_HINTS = ["↑↓ choose", "Enter create", "Esc exit"];
const PREVIEW_HINTS = ["↑↓ choose", "Enter open", "Space close preview", "Ctrl+E edit", "Del delete"];
const PREVIEW_CREATE_HINTS = ["↑↓ choose", "Enter create", "Space close preview"];
const FIRST_START_HINTS = ["Enter create", "Esc exit"];

const CREATE_DETAIL = "Four short questions: name, language, meanings, extra fields";

const marker = (selected: boolean): string => selected ? " > " : "   ";

/** A workbook's name and today's progress, with its word counts below. Narrow terminals drop the bar first, then the count. */
function WorkbookItem({ workbook, selected, showDetail, width }: { workbook: WorkbookSummary; selected: boolean; showDetail: boolean; width: number }): JSX.Element {
  const { bar, label, color } = buildWorkbookProgress(workbook);
  const progress = [...(bar.trim() ? [`${label} ${bar}`] : []), label].find((text) => displayWidth(text) + MIN_NAME_WIDTH + 5 <= width) ?? "";
  const { words, due, rest } = workbookDetail(workbook);
  const detail = [words, due, rest].filter(Boolean).join(" · ");
  const background = selected ? SELECTED_ROW_COLOR : undefined;
  const nameWidth = width - 4 - displayWidth(progress); // The marker, and one space at the right end.
  return <>
    <Text backgroundColor={background}>
      <Text color={selected ? SELECTED_TEXT_COLOR : "white"} bold={selected}>{marker(selected)}{padLine(truncate(workbook.name, nameWidth - (progress ? 1 : 0)), nameWidth)}</Text>
      <ProgressText text={progress} color={color} />{" "}
    </Text>
    {showDetail ? <Text backgroundColor={background} color={selected ? SELECTED_ROW_AUXILIARY_COLOR : AUXILIARY_TEXT_COLOR} wrap="truncate-end">
      {"   "}{words}{due ? <> · <Text color="white">{due}</Text></> : null}{rest ? ` · ${rest}` : ""}{" ".repeat(Math.max(0, width - 3 - displayWidth(detail)))}
    </Text> : null}
  </>;
}

/** One row of the narrow list beside the preview: the name and its review count. */
function NarrowWorkbookItem({ workbook, selected, width }: { workbook: WorkbookSummary; selected: boolean; width: number }): JSX.Element {
  const due = workbook.dueCount ? String(workbook.dueCount) : "-";
  return <Text color={selected ? SELECTED_TEXT_COLOR : "white"} bold={selected} backgroundColor={selected ? SELECTED_ROW_COLOR : undefined}>
    {marker(selected)}{padLine(truncate(workbook.name, width - 5 - due.length), width - 4 - due.length)}{due}{" "}
  </Text>;
}

/** The workbooks, and the row that creates one. */
function WorkbookList({ workbooks, selectedIndex, viewport, spacious, showDetail, width }: { workbooks: WorkbookSummary[]; selectedIndex: number; viewport: number; spacious: boolean; showDetail: boolean; width: number }): JSX.Element {
  const firstRow = firstVisibleIndex(workbooks.length, selectedIndex, viewport);
  return <>
    {workbooks.slice(firstRow, firstRow + viewport).map((workbook, index) => <React.Fragment key={workbook.id}>
      {spacious && index > 0 ? <Text>{" "}</Text> : null}
      <WorkbookItem workbook={workbook} selected={firstRow + index === selectedIndex} showDetail={showDetail} width={width} />
    </React.Fragment>)}
    <Text color={AUXILIARY_TEXT_COLOR}>{`   ${moreIndicator(firstRow, viewport, workbooks.length).trim()}`}</Text>
    <Text color={TABLE_LINE_COLOR}>{"─".repeat(width)}</Text>
    <CreateRow selected={selectedIndex >= workbooks.length} width={width} />
  </>;
}

/** The same list with one row per workbook, for terminals without room for the full one beside the preview. */
function NarrowWorkbookList({ workbooks, selectedIndex, viewport, width }: { workbooks: WorkbookSummary[]; selectedIndex: number; viewport: number; width: number }): JSX.Element {
  const firstRow = firstVisibleIndex(workbooks.length, selectedIndex, viewport);
  return <>
    <Text color={AUXILIARY_TEXT_COLOR}>{padLine("   Workbooks", width - 10)}To review </Text>
    {workbooks.slice(firstRow, firstRow + viewport).map((workbook, index) => <NarrowWorkbookItem key={workbook.id} workbook={workbook} selected={firstRow + index === selectedIndex} width={width} />)}
    <Text color={AUXILIARY_TEXT_COLOR}>{`   ${moreIndicator(firstRow, viewport, workbooks.length).trim()}`}</Text>
    <CreateRow selected={selectedIndex >= workbooks.length} width={width} />
  </>;
}

function CreateRow({ selected, width }: { selected: boolean; width: number }): JSX.Element {
  return <Text color={selected ? SELECTED_TEXT_COLOR : ACCENT_COLOR} bold={selected} backgroundColor={selected ? SELECTED_ROW_COLOR : undefined}>{padLine(`${marker(selected)}+ New workbook`, width)}</Text>;
}

export function WorkbookMenuScreen({
  workbooks,
  selectedIndex,
  onSelectedIndexChange,
  previewOpen,
  onPreviewOpenChange,
  onOpenWorkbook,
  onCreateWorkbook,
  onEditWorkbook,
  onDeleteWorkbook,
  onQuit,
}: {
  workbooks: WorkbookSummary[];
  selectedIndex: number;
  onSelectedIndexChange: (index: number) => void;
  previewOpen: boolean;
  onPreviewOpenChange: (open: boolean) => void;
  onOpenWorkbook: (workbook: WorkbookSummary) => void;
  onCreateWorkbook: () => void;
  onEditWorkbook: (workbook: WorkbookSummary) => void;
  onDeleteWorkbook: (workbook: WorkbookSummary) => void;
  onQuit: () => void;
}): JSX.Element {
  const { width, height } = useTerminalSize();
  const menuWidth = Math.max(1, Math.min(WORKBOOK_MENU_WIDTH, width - 4));
  const { topRows, compact, spacious, viewport } = workbookMenuLayout(height, workbooks.length);
  const selected: WorkbookSummary | undefined = workbooks[selectedIndex]; // The row after the last workbook creates one.

  useInput((input, key) => {
    if (key.ctrl && input === "c") onQuit();
    else if (key.escape) { if (previewOpen && workbooks.length) onPreviewOpenChange(false); else onQuit(); }
    else if (input === " ") { if (workbooks.length) onPreviewOpenChange(!previewOpen); }
    else if (key.upArrow) onSelectedIndexChange(selectedIndex <= 0 ? workbooks.length : selectedIndex - 1);
    else if (key.downArrow) onSelectedIndexChange(selectedIndex >= workbooks.length ? 0 : selectedIndex + 1);
    else if (key.delete) { if (selected) onDeleteWorkbook(selected); }
    else if (key.ctrl && input.toLowerCase() === "e") { if (selected) onEditWorkbook(selected); }
    else if (key.return) { if (selected) onOpenWorkbook(selected); else onCreateWorkbook(); }
  });

  const title = <Text color="cyan" bold>{centerLine(TITLE, width)}</Text>;
  const summary = <Text color={AUXILIARY_TEXT_COLOR}>{centerLine(reviewSummary(workbooks), width)}</Text>;
  const blank = <Text>{" "}</Text>;
  const hints = (items: string[], hintWidth = menuWidth) => <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{hintLines(items, hintWidth, 1, " · ")[0]}</Text>;

  if (workbooks.length === 0) return <Box flexDirection="column">
    {compact ? null : blank}
    {title}
    {blank}
    <Box width={width} justifyContent="center"><Box width={menuWidth} flexDirection="column">
      <Text>A workbook holds the words you want to learn for one language or topic.</Text>
      {blank}
      <CreateRow selected width={menuWidth} />
      <Text color={SELECTED_ROW_AUXILIARY_COLOR} backgroundColor={SELECTED_ROW_COLOR}>{padLine(`   ${CREATE_DETAIL}`, menuWidth)}</Text>
      {blank}
      {hints(FIRST_START_HINTS)}
    </Box></Box>
  </Box>;

  if (previewOpen) {
    const layout = workbookPreviewLayout(width, height, workbooks.length);
    const { listWidth, previewWidth, rows } = layout;
    const list = { workbooks, selectedIndex, viewport: layout.viewport, width: listWidth };
    const totalWidth = previewWidth + (listWidth ? listWidth + 5 : 0);
    return <Box flexDirection="column">
      {Array.from({ length: layout.topRows }, (_, index) => <React.Fragment key={index}>{blank}</React.Fragment>)}
      {title}
      {layout.summary ? summary : null}
      {layout.compact ? null : blank}
      <Box width={width} justifyContent="center"><Box width={totalWidth} flexDirection="column">
        <Box height={rows}>
          {listWidth ? <>
            <Box width={listWidth} flexDirection="column">
              {layout.fullList ? <WorkbookList {...list} spacious={layout.spacious} showDetail /> : <NarrowWorkbookList {...list} />}
            </Box>
            <Box width={5} paddingLeft={2}><Text color={TABLE_LINE_COLOR}>{Array.from({ length: rows }, () => "│").join("\n")}</Text></Box>
          </> : null}
          <Box width={previewWidth} flexDirection="column">
            {selected ? <WorkbookPreview workbook={selected} width={previewWidth} rows={rows} /> : <>
              <Text color="white" bold>{listWidth ? "" : "+ "}New workbook</Text>
              <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{CREATE_DETAIL}</Text>
            </>}
          </Box>
        </Box>
        {layout.compact ? null : blank}
        {hints(selected ? PREVIEW_HINTS : PREVIEW_CREATE_HINTS, totalWidth)}
      </Box></Box>
    </Box>;
  }

  return <Box flexDirection="column">
    {Array.from({ length: topRows }, (_, index) => <React.Fragment key={index}>{blank}</React.Fragment>)}
    {title}
    {compact ? null : <>{summary}{blank}</>}
    <Box width={width} justifyContent="center"><Box width={menuWidth} flexDirection="column">
      <WorkbookList workbooks={workbooks} selectedIndex={selectedIndex} viewport={viewport} spacious={spacious} showDetail={!compact} width={menuWidth} />
      {compact ? null : blank}
      {hints(selected ? WORKBOOK_HINTS : CREATE_HINTS)}
    </Box></Box>
  </Box>;
}
