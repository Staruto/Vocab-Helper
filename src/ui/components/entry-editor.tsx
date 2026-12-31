import { useMemo } from "react";
import { Box, Text } from "ink";
import { addMissingFields, fieldNameLength, pasteEntryText, tagTypeAt, type EntryTextContext } from "../../domain/entry-text.js";
import type { DetailDraft, DetailEditorAction, DetailEditorState } from "../../state/detail-editor.js";
import { editorLayout } from "../display/editor-display.js";
import { displayWidth, truncate } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, TABLE_LINE_COLOR, TITLE_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
import { draftEntry, useEntryPage } from "../use-entry-page.js";
import { EntryPageRow } from "./entry-details.js";
import { PageTitle } from "./page-title.js";
import { TextArea } from "./text-area.js";

/** The draft as its page will look. A page that is too tall moves along with the caret. */
function DraftPreview({ context, editor, draft, width, rows }: { context: EntryTextContext; editor: DetailEditorState; draft: DetailDraft; width: number; rows: number }): JSX.Element {
  const { workbook, tagTypes } = context;
  const entry = useMemo(() => draftEntry(editor.original, draft.content, tagTypes), [editor.original, draft, tagTypes]);
  const page = useEntryPage(workbook, entry, tagTypes, width)!;
  const visible = Math.max(1, rows - 2);
  const lines = editor.text.split("\n").length;
  const line = editor.text.slice(0, editor.cursor).split("\n").length - 1;
  const first = Math.round(Math.max(0, page.rows.length - visible) * line / Math.max(1, lines - 1));
  return <>
    <PageTitle text={entry.vocabulary || "…"} width={width} />
    <Text> </Text>
    {page.rows.slice(first, first + visible).map((spans, index) => <EntryPageRow key={index} spans={spans} />)}
  </>;
}

/** The text of a word that is added or edited, with a line for each field, beside a preview where the terminal has room. */
export function EntryEditor({ context, editor, draft, width, height, dispatch }: {
  context: EntryTextContext; editor: DetailEditorState; draft: DetailDraft; width: number; /** Rows of the terminal. */ height: number;
  dispatch: (action: DetailEditorAction) => void;
}): JSX.Element {
  const { original } = editor;
  const { spacious, textRows, textWidth, dividerWidth, previewWidth } = editorLayout(height, width);
  const title = truncate(original ? `Edit - ${original.vocabulary}` : "New Vocabulary", width);
  const record = original?.testCount ? `  Tests ${original.testCount} · Error count ${original.errorCount}` : "";
  const left = Math.floor((width - displayWidth(title + record)) / 2);
  return <Box flexDirection="column">
    {left >= 0 ? <Text>{" ".repeat(left)}<Text color={TITLE_COLOR} bold>{title}</Text><Text color={AUXILIARY_TEXT_COLOR}>{record}</Text></Text> : <PageTitle text={title} width={width} />}
    {spacious ? <Text> </Text> : null}
    <Text color={ACCENT_COLOR}>{"▔".repeat(width)}</Text>
    <Box>
      <Box flexDirection="column" width={textWidth}>
        <TextArea value={editor.text} onChange={(text, cursor) => dispatch({ type: "change", text, cursor })} width={textWidth} rows={textRows} focus initialCursor={editor.cursor}
          addFields={(state) => addMissingFields(state, context)}
          paste={(before, pasted) => pasteEntryText(before.text, pasted, context)}
          onEnter={(state) => { const tagType = tagTypeAt(state, context); return tagType && (() => dispatch({ type: "openTags", tagType })); }}
          lineStyle={(line, number) => ({ nameLength: fieldNameLength(line, context), markColor: original && draft.lines.has(number) ? YELLOW_TIER_COLOR : undefined })}
          placeholder={["Paste or type a word here. For example:", "", `${context.workbook.vocabularyLabel}: ...`, `${context.workbook.meaningAttributes[0]?.label ?? "Meaning"}: ...`]} />
      </Box>
      {previewWidth ? <>
        <Box width={dividerWidth} paddingLeft={2}><Text color={TABLE_LINE_COLOR}>{Array.from({ length: textRows }, () => "│").join("\n")}</Text></Box>
        <Box flexDirection="column" width={previewWidth} height={textRows}><DraftPreview context={context} editor={editor} draft={draft} width={previewWidth} rows={textRows} /></Box>
      </> : null}
    </Box>
    {spacious ? <Text> </Text> : null}
  </Box>;
}
