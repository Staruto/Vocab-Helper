import { Box, Text, useInput } from "ink";
import type { WorkbookRow } from "../../data/db.js";
import { canRememberImportPath, changedWordCount, filterImportRows, IMPORT_FILTERS, selectedImportIndex, visibleImportRows, type ImportFilter, type ImportFocus, type ImportPreviewMode, type ImportPreviewRow } from "../../state/import-preview.js";
import type { Intent } from "../../state/orchestration.js";
import { HintBar, type KeyHint } from "../components/hint-bar.js";
import { PageTitle } from "../components/page-title.js";
import { ScrollRows } from "../components/scroll-rows.js";
import { rowMarker, SettingEditRow, SettingRow } from "../components/setting-rows.js";
import { fitImportRows, importDetailRows, importRowColors, importRowStatus, importScreenLayout, importSummaryLines, importTextRows, testDataDescription, type ImportDetailRow, type ImportLine } from "../display/import-display.js";
import { displayWidth, padLine } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, DANGER_COLOR, DIFF_TEXT_COLOR, FOCUS_BAR_TEXT_COLOR, GRAY_TIER_COLOR } from "../theme.js";
import { firstVisibleIndex, moreIndicator } from "../viewport.js";

const FILTER_LABELS: Record<ImportFilter, string> = { all: "All", new: "New", changed: "Changed", unchanged: "Unchanged", problems: "Problems" };
const LABEL_WIDTH = 17;
const STATUS_WIDTH = 18;

type ImportScreenProps = { mode: ImportPreviewMode; workbook: WorkbookRow; width: number; rows: number; dispatch: (intent: Intent) => void };

function focusHints(focus: ImportFocus, row?: ImportPreviewRow): readonly KeyHint[] {
  switch (focus) {
    case "source": return ["←→ source"];
    case "path": return ["Enter load file", ["Ctrl+U clear", "Ctrl+U"]];
    case "remember": case "testData": return ["Space change"];
    case "filters": return ["←→ filter"];
    case "records": return [["←→ pages", "←→"], ...(row?.item ? [[row.excluded ? "Space include" : "Space leave out", "Space"] as const] : []), ["Enter details", "Enter"]];
  }
}

function DetailLine({ row, indent = "" }: { row?: ImportDetailRow; indent?: string }): JSX.Element {
  return <Text wrap="truncate-end">{indent || (row?.spans.length ? "" : " ")}{row?.spans.map((span, index) => <Text key={index} color={span.color} backgroundColor={span.background}>{span.text}</Text>)}</Text>;
}

/** A record in the list, colored by what importing it does. */
function RecordRow({ row, focused, wordWidth, meaningWidth, width }: { row: ImportPreviewRow; focused: boolean; wordWidth: number; meaningWidth: number; width: number }): JSX.Element {
  const status = importRowStatus(row);
  const { background, bar } = importRowColors(row);
  const check = row.item ? row.excluded ? "[ ] " : "[x] " : " -  ";
  const meaning = meaningWidth ? `${padLine(row.record.entry?.meanings[0] ?? "", meaningWidth)} ` : "";
  const text = `${rowMarker(focused)}${check}${padLine(row.record.vocabulary || "(no word)", wordWidth)} ${meaning}`;
  const filler = " ".repeat(Math.max(0, width - displayWidth(text) - STATUS_WIDTH));
  if (focused) return <Text wrap="truncate-end" color={FOCUS_BAR_TEXT_COLOR} backgroundColor={bar}>{text}{padLine(status.text, STATUS_WIDTH)}{filler}</Text>;
  return <Text wrap="truncate-end" color={background ? DIFF_TEXT_COLOR : row.excluded ? AUXILIARY_TEXT_COLOR : undefined} backgroundColor={background}>
    {text}<Text color={background ? DIFF_TEXT_COLOR : status.color}>{padLine(status.text, STATUS_WIDTH)}</Text>{filler}
  </Text>;
}

export function ImportScreen({ mode, workbook, width, rows: terminalRows, dispatch }: ImportScreenProps): JSX.Element {
  const canRemember = canRememberImportPath(mode, workbook);
  const { sideBySide, spacious, listWidth, detailWidth, listRows, detailRows } = importScreenLayout(terminalRows, width, 2 + (mode.pasted ? 0 : 1) + (canRemember ? 1 : 0), mode.rows.length);
  const { focus, filter } = mode;
  const rows = visibleImportRows(mode);
  const index = selectedImportIndex(mode, rows);
  const selected: ImportPreviewRow | undefined = rows[index];

  useInput((input, key) => {
    if (mode.pending === "saving") return;
    if (key.escape) {
      if (mode.detailOpen) dispatch({ type: "importDetailToggled" });
      else if (focus === "path" && mode.pathBuffer !== mode.path) dispatch({ type: "importPathBufferChanged", path: mode.path });
      else dispatch({ type: "modeCancelled", message: "Import cancelled. No entries were written." });
      return;
    }
    if (mode.pending) return;
    if (key.ctrl && input === "s") { dispatch({ type: "importConfirmed" }); return; }
    if (mode.detailOpen) {
      if (key.return) dispatch({ type: "importDetailToggled" });
      else if (input === " ") dispatch({ type: "importRecordToggled" });
      return; // Up and Down scroll the details.
    }
    if (key.upArrow || key.downArrow) { dispatch({ type: "importPreviewMoved", delta: key.upArrow ? -1 : 1 }); return; }
    if (focus === "path") {
      if (key.return) dispatch({ type: "importPathLoadRequested", path: mode.pathBuffer });
      else if (key.ctrl && input === "u") dispatch({ type: "importPathBufferChanged", path: "" });
      return; // Everything else is typed into the path.
    }
    if (mode.pasted && !key.ctrl && !key.meta && input.toLowerCase() === "e") { dispatch({ type: "importTextOpened" }); return; }
    if (!key.ctrl && !key.meta && input.toLowerCase() === "r") { dispatch({ type: "importReloadRequested" }); return; }
    const sideways = key.leftArrow ? -1 : key.rightArrow ? 1 : 0;
    if (focus === "source") {
      if (input === " " || key.return || sideways) dispatch({ type: "importSourceSwitched" });
    } else if (focus === "remember" || focus === "testData") {
      if (input === " " || key.return || sideways) dispatch({ type: focus === "remember" ? "importRememberToggled" : "importTestDataToggled" });
    } else if (focus === "filters") {
      if (sideways) dispatch({ type: "importPreviewFilterChanged", filter: IMPORT_FILTERS[(IMPORT_FILTERS.indexOf(filter) + sideways + IMPORT_FILTERS.length) % IMPORT_FILTERS.length] });
    } else if (sideways) dispatch({ type: "importPreviewPageChanged", delta: sideways, pageSize: listRows });
    else if (input === " ") dispatch({ type: "importRecordToggled" });
    else if (key.return) dispatch({ type: "importDetailToggled" });
  });

  const title = <PageTitle text={`Import - ${workbook.name}`} width={width} />;
  const message: ImportLine[] = mode.pending ? [{ text: mode.pending === "saving" ? "Importing entries..." : "Reading the file...", color: AUXILIARY_TEXT_COLOR }]
    : mode.error ? [{ text: mode.error, color: DANGER_COLOR }] : [];

  if (mode.detailOpen && selected) {
    const status = importRowStatus(selected);
    const lines = [...importTextRows(message, width - 4), ...importDetailRows(selected, width - 4)];
    return <Box flexDirection="column">
      {title}
      <Text wrap="truncate-end">{"  "}<Text bold>{selected.record.vocabulary || "(no word)"}</Text><Text color={status.color}>{`  ${status.text}`}</Text><Text color={AUXILIARY_TEXT_COLOR}>{`  Line ${selected.record.line}`}</Text></Text>
      <Text>{" "}</Text>
      <ScrollRows key={selected.record.recordNumber} maxRows={Math.max(2, terminalRows - 5)} width={width}
        rows={lines.map((line, lineIndex) => ({ id: String(lineIndex), element: <DetailLine row={line} indent="  " /> }))} />
      <HintBar width={width} indent={2} hints={[...(selected.item ? [selected.excluded ? "Space include" : "Space leave out"] : []), "Ctrl+S import", "Enter/Esc back"]} />
    </Box>;
  }

  const option = (id: ImportFocus, label: string, value: string, note: string, active: boolean) => <SettingRow focused={focus === id} width={width}
    cells={[{ text: rowMarker(focus === id) + padLine(label, LABEL_WIDTH), color: active ? undefined : AUXILIARY_TEXT_COLOR }, { text: value, color: active ? undefined : AUXILIARY_TEXT_COLOR }, { text: note && value ? `  ${note}` : note, color: AUXILIARY_TEXT_COLOR }]} />;
  const defaultNote = workbook.importDefaults.source === "paste" ? "default file" : "opens first in /import";
  const fileNote = canRemember || !mode.path ? "" : `  ${defaultNote}`;
  const hasChanges = changedWordCount(mode) > 0;
  const wordWidth = sideBySide ? listWidth - 9 - STATUS_WIDTH : Math.max(8, Math.min(28, Math.floor((width - 8 - STATUS_WIDTH) * 0.4)));
  const meaningWidth = sideBySide ? 0 : Math.max(4, width - 10 - wordWidth - STATUS_WIDTH);
  const first = firstVisibleIndex(rows.length, Math.max(0, index), listRows);
  const shown = rows.slice(first, first + listRows);
  // Keep the area below the list still while filters change, without a gap below short files.
  const blankRows = sideBySide ? 0 : Math.min(listRows, Math.max(1, mode.rows.length)) - Math.max(1, shown.length);
  const about = focus === "records" && selected ? importDetailRows(selected, detailWidth) : importTextRows(importSummaryLines(mode, detailRows === 1), detailWidth);
  const heading: ImportDetailRow[] = sideBySide && focus === "records" && selected
    ? [{ spans: [{ text: padLine(selected.record.vocabulary || "(no word)", Math.min(displayWidth(selected.record.vocabulary || "(no word)"), detailWidth - 12)) }, { text: `  Line ${selected.record.line}`, color: AUXILIARY_TEXT_COLOR }] }, { spans: [] }] : [];
  const messages = importTextRows(message, detailWidth);
  const detail = [...heading, ...fitImportRows([...messages, ...about], detailRows - heading.length)];
  const gap = spacious ? <Text>{" "}</Text> : null;
  const headers = [padLine(workbook.vocabularyLabel, wordWidth), ...(meaningWidth ? [padLine(workbook.meaningAttributes[0]?.label ?? "", meaningWidth)] : []), "Status"].join(" ");

  const list = <>
    <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{`        ${headers}`}</Text>
    {shown.length ? shown.map((row, rowIndex) => <RecordRow key={row.record.recordNumber} row={row} focused={focus === "records" && first + rowIndex === index} wordWidth={wordWidth} meaningWidth={meaningWidth} width={listWidth} />)
      : <Text color={AUXILIARY_TEXT_COLOR}>{"        No records here."}</Text>}
    {Array.from({ length: Math.max(0, blankRows) }, (_, blank) => <Text key={`blank-${blank}`}>{" "}</Text>)}
    <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{rows.length > listRows ? `  ${index + 1}/${rows.length}  ${moreIndicator(first, listRows, rows.length).trim()}` : " "}</Text>
  </>;
  const details = Array.from({ length: detailRows }, (_, line) => <DetailLine key={`detail-${line}`} row={detail[line]} indent={sideBySide ? "" : "  "} />);

  return <Box flexDirection="column">
    {title}
    {gap}
    {option("source", "Source", `‹ ${mode.pasted ? "Paste" : "File"} ›`, mode.pasted ? "E edits the text" : "or type and paste records", true)}
    {mode.pasted ? null : focus === "path"
      ? <SettingEditRow before={padLine("File", LABEL_WIDTH)} value={mode.pathBuffer} inputWidth={Math.max(1, width - LABEL_WIDTH - 5)} width={width} inputKey={`import-path-${mode.path}`}
          onChange={(path) => dispatch({ type: "importPathBufferChanged", path })} />
      : <SettingRow width={width} cells={[{ text: rowMarker(false) + padLine("File", LABEL_WIDTH) }, { text: padLine(mode.path, Math.min(displayWidth(mode.path), Math.max(1, width - LABEL_WIDTH - 5 - displayWidth(fileNote))), "middle") }, { text: fileNote, color: AUXILIARY_TEXT_COLOR }]} />}
    {canRemember ? option("remember", "Remember file", `‹ ${mode.remember ? "On" : "Off"} ›`, workbook.importDefaults.source === "paste" ? "becomes the default file" : defaultNote, true) : null}
    {option("testData", "Test data", hasChanges ? `‹ ${mode.preserveTestData ? "Keep" : "Reset"} ›` : "", testDataDescription(mode), hasChanges)}
    <Text color={ACCENT_COLOR}>{"▔".repeat(width)}</Text>
    <Text wrap="truncate-end">{"  "}{IMPORT_FILTERS.map((id) => {
      const active = id === filter;
      const count = filterImportRows(mode.rows, id).length;
      return <Text key={id} inverse={active} color={active ? focus === "filters" ? ACCENT_COLOR : "white" : count ? undefined : AUXILIARY_TEXT_COLOR} backgroundColor={active ? FOCUS_BAR_TEXT_COLOR : undefined}>{` ${FILTER_LABELS[id]} ${count} `}</Text>;
    }).flatMap((element, position) => position ? [" ", element] : [element])}</Text>
    {gap}
    {sideBySide
      ? <Box height={detailRows}>
          <Box flexDirection="column" width={listWidth}>{list}</Box>
          <Box flexDirection="column" width={4}>{Array.from({ length: detailRows }, (_, line) => <Text key={line} color={GRAY_TIER_COLOR}>{" │  "}</Text>)}</Box>
          <Box flexDirection="column" width={detailWidth}>{details}</Box>
        </Box>
      : <>{list}{gap}{details}</>}
    {gap}
    <HintBar width={width} indent={2} hints={[["↑↓ choose", "↑↓"], ...focusHints(focus, selected), ...(mode.pasted ? [["E edit text", "E"] as const] : focus === "path" || !mode.path ? [] : [["R reload", "R"] as const]), "Ctrl+S import", ["Esc cancel", "Esc"]]} />
  </Box>;
}
