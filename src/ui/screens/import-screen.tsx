import { Box, Text, useInput } from "ink";
import type { WorkbookRow } from "../../data/db.js";
import { canRememberImportPath, changedWordCount, filterImportRows, IMPORT_FILTERS, selectedImportIndex, visibleImportRows, type ImportFilter, type ImportFocus, type ImportPreviewMode, type ImportPreviewRow } from "../../state/import-preview.js";
import type { Intent } from "../../state/orchestration.js";
import { ScrollRows } from "../components/scroll-rows.js";
import { padCell, rowMarker, SettingEditRow, SettingFooter, SettingRow, type KeyHint } from "../components/setting-rows.js";
import { fitImportLines, importDetailLines, importRowStatus, importScreenLayout, importSummaryLines, testDataDescription, wrapImportLine, type ImportLine } from "../display/import-display.js";
import { centerLine } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, DANGER_COLOR, FOCUS_BAR_TEXT_COLOR } from "../theme.js";
import { firstVisibleIndex, moreIndicator } from "../viewport.js";

const FILTER_LABELS: Record<ImportFilter, string> = { all: "All", new: "New", changed: "Changed", unchanged: "Unchanged", problems: "Problems" };
const LABEL_WIDTH = 17;
const STATUS_WIDTH = 18;

type ImportScreenProps = { mode: ImportPreviewMode; workbook: WorkbookRow; width: number; rows: number; dispatch: (intent: Intent) => void };

function focusHints(focus: ImportFocus, row?: ImportPreviewRow): readonly KeyHint[] {
  switch (focus) {
    case "path": return ["Enter load file", ["Ctrl+U clear", "Ctrl+U"]];
    case "remember": case "testData": return ["Space change"];
    case "filters": return ["←/→ filter"];
    case "records": return [["←/→ pages", "←/→"], ...(row?.item ? [[row.excluded ? "Space include" : "Space leave out", "Space"] as const] : []), ["Enter details", "Enter"]];
  }
}

export function ImportScreen({ mode, workbook, width, rows: terminalRows, dispatch }: ImportScreenProps): JSX.Element {
  const { listRows, detailRows } = importScreenLayout(terminalRows);
  const { focus, filter } = mode;
  const rows = visibleImportRows(mode);
  const index = selectedImportIndex(mode, rows);
  const selected: ImportPreviewRow | undefined = rows[index];
  const lineWidth = Math.max(1, width - 2);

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
    if (!key.ctrl && !key.meta && input.toLowerCase() === "r") { dispatch({ type: "importReloadRequested" }); return; }
    const sideways = key.leftArrow ? -1 : key.rightArrow ? 1 : 0;
    if (focus === "remember" || focus === "testData") {
      if (input === " " || key.return || sideways) dispatch({ type: focus === "remember" ? "importRememberToggled" : "importTestDataToggled" });
    } else if (focus === "filters") {
      if (sideways) dispatch({ type: "importPreviewFilterChanged", filter: IMPORT_FILTERS[(IMPORT_FILTERS.indexOf(filter) + sideways + IMPORT_FILTERS.length) % IMPORT_FILTERS.length] });
    } else if (sideways) dispatch({ type: "importPreviewPageChanged", delta: sideways, pageSize: listRows });
    else if (input === " ") dispatch({ type: "importRecordToggled" });
    else if (key.return) dispatch({ type: "importDetailToggled" });
  });

  const title = <Text color="cyan" bold>{centerLine(`Import - ${workbook.name}`, width)}</Text>;
  const message: ImportLine[] = mode.pending ? [{ text: mode.pending === "saving" ? "Importing entries..." : "Reading the file...", color: AUXILIARY_TEXT_COLOR }]
    : mode.error ? [{ text: mode.error, color: DANGER_COLOR }] : [];

  if (mode.detailOpen && selected) {
    const status = importRowStatus(selected);
    const lines = [...message, ...importDetailLines(selected, Infinity)].flatMap((line) => wrapImportLine(line, lineWidth - 2));
    return <Box flexDirection="column">
      {title}
      <Text wrap="truncate-end">{"  "}<Text bold>{selected.record.vocabulary || "(no word)"}</Text><Text color={status.color}>{`  ${status.text}`}</Text><Text color={AUXILIARY_TEXT_COLOR}>{`  Line ${selected.record.line}`}</Text></Text>
      <Text>{" "}</Text>
      <ScrollRows key={selected.record.recordNumber} maxRows={Math.max(2, terminalRows - 5)} width={width}
        rows={lines.map((line, lineIndex) => ({ id: String(lineIndex), element: <Text color={line.color} wrap="truncate-end">{`  ${line.text}`}</Text> }))} />
      <SettingFooter width={width} hints={[...(selected.item ? [selected.excluded ? "Space include" : "Space leave out"] : []), "Ctrl+S import", "Enter/Esc back"]} />
    </Box>;
  }

  const option = (id: ImportFocus, label: string, value: string, note: string, active: boolean) => <SettingRow focused={focus === id} width={width}
    cells={[{ text: rowMarker(focus === id) + padCell(label, LABEL_WIDTH), color: active ? undefined : AUXILIARY_TEXT_COLOR }, { text: value, color: active ? undefined : AUXILIARY_TEXT_COLOR }, { text: note && value ? `  ${note}` : note, color: AUXILIARY_TEXT_COLOR }]} />;
  const canRemember = canRememberImportPath(mode, workbook);
  const hasChanges = changedWordCount(mode) > 0;
  const wordWidth = Math.max(8, Math.min(28, Math.floor((width - 8 - STATUS_WIDTH) * 0.4)));
  const meaningWidth = Math.max(4, width - 8 - wordWidth - 2 - STATUS_WIDTH);
  const first = firstVisibleIndex(rows.length, Math.max(0, index), listRows);
  const shown = rows.slice(first, first + listRows);
  // Keep the detail area still while filters change, without a gap below short files.
  const blankRows = Math.min(listRows, Math.max(1, mode.rows.length)) - Math.max(1, shown.length);
  const about = focus === "records" && selected ? importDetailLines(selected, lineWidth - 2) : importSummaryLines(mode, detailRows === 1);
  const detail = fitImportLines([...message, ...about], detailRows);

  return <Box flexDirection="column">
    {title}
    {focus === "path"
      ? <SettingEditRow before={padCell("File", LABEL_WIDTH)} value={mode.pathBuffer} inputWidth={Math.max(1, width - LABEL_WIDTH - 5)} width={width} inputKey={`import-path-${mode.path}`}
          onChange={(path) => dispatch({ type: "importPathBufferChanged", path })} />
      : <SettingRow width={width} cells={[{ text: rowMarker(false) + padCell("File", LABEL_WIDTH) }, { text: padCell(mode.path, Math.max(1, width - LABEL_WIDTH - 5), "middle") }]} />}
    {option("remember", "Remember file", canRemember ? `‹ ${mode.remember ? "On" : "Off"} ›` : "", canRemember ? "opens first in /import" : "Already opens first in /import", canRemember)}
    {option("testData", "Test data", hasChanges ? `‹ ${mode.preserveTestData ? "Keep" : "Reset"} ›` : "", testDataDescription(mode), hasChanges)}
    <Text color={ACCENT_COLOR}>{"▔".repeat(width)}</Text>
    <Text wrap="truncate-end">{"  "}{IMPORT_FILTERS.map((id) => {
      const active = id === filter;
      return <Text key={id} inverse={active} color={active ? focus === "filters" ? ACCENT_COLOR : "white" : undefined} backgroundColor={active ? FOCUS_BAR_TEXT_COLOR : undefined}>{` ${FILTER_LABELS[id]} ${filterImportRows(mode.rows, id).length} `}</Text>;
    }).flatMap((element, position) => position ? [" ", element] : [element])}</Text>
    <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{`        ${padCell(workbook.vocabularyLabel, wordWidth)} ${padCell(workbook.meaningAttributes[0]?.label ?? "", meaningWidth)} Status`}</Text>
    {shown.length ? shown.map((row, rowIndex) => {
      const focused = focus === "records" && first + rowIndex === index;
      const status = importRowStatus(row);
      const color = row.excluded ? AUXILIARY_TEXT_COLOR : undefined;
      const check = row.item ? row.excluded ? "[ ] " : "[x] " : " -  ";
      return <SettingRow key={row.record.recordNumber} focused={focused} width={width} cells={[
        { text: `${rowMarker(focused)}${check}${padCell(row.record.vocabulary || "(no word)", wordWidth)} `, color },
        { text: `${padCell(row.record.entry?.meanings[0] ?? "", meaningWidth)} `, color },
        { text: padCell(status.text, STATUS_WIDTH), color: status.color },
      ]} />;
    }) : <Text color={AUXILIARY_TEXT_COLOR}>{"        No records here."}</Text>}
    {Array.from({ length: Math.max(0, blankRows) }, (_, blank) => <Text key={`blank-${blank}`}>{" "}</Text>)}
    <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{`  ${rows.length ? `${index + 1}/${rows.length}` : ""}  ${moreIndicator(first, listRows, rows.length).trim()}`}</Text>
    {Array.from({ length: detailRows }, (_, line) => <Text key={`detail-${line}`} color={detail[line]?.color} wrap="truncate-end">{`  ${detail[line]?.text ?? ""}`}</Text>)}
    <SettingFooter width={width} hints={[["↑↓ select", "↑↓"], ...focusHints(focus, selected), ...(focus === "path" ? [] : [["R reload", "R"] as const]), "Ctrl+S import", ["Esc cancel", "Esc"]]} />
  </Box>;
}
