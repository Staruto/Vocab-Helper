import { useMemo } from "react";
import { Box, Text, useInput } from "ink";
import type { EntryRow, TagType, WorkbookRow } from "../../data/db.js";
import { blankImportRecord, parseLabeledTextImport } from "../../domain/import.js";
import type { SavedWords } from "../../domain/saved-words.js";
import { countImportText, type ImportTextMode } from "../../state/import-preview.js";
import type { Intent } from "../../state/orchestration.js";
import { HintBar, type KeyHint } from "../components/hint-bar.js";
import { PageTitle } from "../components/page-title.js";
import { rowMarker, SettingRow } from "../components/setting-rows.js";
import { TextArea } from "../components/text-area.js";
import { importTextSummary, importTextLayout } from "../display/import-display.js";
import { insertRecord } from "../text-area-model.js";
import { padLine } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, DANGER_COLOR } from "../theme.js";

const LABEL_WIDTH = 17;

type ImportTextScreenProps = { mode: ImportTextMode; text: string; entries: EntryRow[]; tagTypes: TagType[]; savedWords: SavedWords; workbook: WorkbookRow; width: number; rows: number; dispatch: (intent: Intent) => void };

/** Where records are typed or pasted, before they go through the same preview as a file. */
export function ImportTextScreen({ mode, text, entries, tagTypes, savedWords, workbook, width, rows, dispatch }: ImportTextScreenProps): JSX.Element {
  const { spacious, textRows } = importTextLayout(rows);
  const onSource = mode.focus === "source";
  const summary = useMemo(() => {
    const preview = parseLabeledTextImport(text, workbook, tagTypes);
    return importTextSummary(preview.records.length, countImportText(preview, entries, { workbook, tagTypes, savedWords }));
  }, [text, entries, tagTypes, savedWords, workbook]);
  const template = useMemo(() => blankImportRecord(workbook, tagTypes), [workbook, tagTypes]);

  useInput((input, key) => {
    if (key.escape) dispatch({ type: "modeCancelled", message: text.trim() ? "Import cancelled. /import paste still has your text." : "Import cancelled. No entries were written." });
    else if (key.ctrl && input === "p") dispatch({ type: "importDraftPreviewed" });
    else if (!onSource) return; // Everything else goes to the editor.
    else if (key.downArrow) dispatch({ type: "importTextFocused", focus: "text" });
    else if (input === " " || key.return || key.leftArrow || key.rightArrow) dispatch({ type: "importSourceSwitched" });
  });

  const gap = spacious ? <Text>{" "}</Text> : null;
  const hints: KeyHint[] = onSource ? ["↓ text", "←→ source"] : [["↑↓ move", "↑↓"], ["Ctrl+T blank record", "Ctrl+T record"], ["Ctrl+U clear", "Ctrl+U"]];
  return <Box flexDirection="column">
    <PageTitle text={`Import - ${workbook.name}`} width={width} />
    {gap}
    <SettingRow focused={onSource} width={width} cells={[{ text: rowMarker(onSource) + padLine("Source", LABEL_WIDTH) }, { text: "‹ Paste ›" }, { text: "  or import a file", color: AUXILIARY_TEXT_COLOR }]} />
    <Text color={ACCENT_COLOR}>{"▔".repeat(width)}</Text>
    <TextArea value={text} onChange={(next) => { if (next !== text) dispatch({ type: "importDraftChanged", text: next }); }} width={width} rows={textRows} focus={!onSource} initialLine={mode.line} addFields={(state) => insertRecord(state, template)}
      placeholder={["Paste or type records here. For example:", "", `${workbook.vocabularyLabel}: ...`, `${workbook.meaningAttributes[0]?.label ?? "Meaning"}: ...`, "", "Leave a blank line between records."]}
      onLeaveTop={() => dispatch({ type: "importTextFocused", focus: "source" })} />
    {gap}
    <Text wrap="truncate-end" color={mode.error ? DANGER_COLOR : undefined}>{`  ${mode.error ?? summary}`}</Text>
    {gap}
    <HintBar width={width} indent={2} hints={[...hints, "Ctrl+P preview", ["Esc cancel", "Esc"]]} />
  </Box>;
}
