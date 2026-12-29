import React from "react";
import { Box, Text } from "ink";
import { EntryRow, TagType, WorkbookRow } from "../../data/db.js";
import { buildDetailSections, buildReviewFields, DetailField } from "../display/detail-display.js";
import { similarWordLines } from "../../domain/similar-words.js";
import { wrapStyledText } from "../../domain/styled-text.js";
import { detailEditRows, detailRowChanged, detailRowValue, DetailEditRow, DetailEditorState } from "../../state/detail-editor.js";
import { CaretInputLine } from "./text-input.js";
import { ScrollRows } from "./scroll-rows.js";
import { firstVisibleIndex, moreIndicator } from "../viewport.js";
import { displayWidth, padLine, truncate, centerLine } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, SELECTED_TEXT_COLOR, YELLOW_TIER_COLOR, TAG_BADGE_COLOR, tierColor } from "../theme.js";

export function wrapDetailText(value: string, width: number): string[] {
  if (width <= 0) return [""];
  const chunks: string[] = [];
  let current = "";
  for (const char of Array.from(value)) {
    if (displayWidth(current + char) > width && current) {
      chunks.push(current);
      current = "";
    }
    current += char;
  }
  if (current || chunks.length === 0) chunks.push(current);
  return chunks;
}

function detailFieldLines(field: DetailField, width: number, keyWidth: number, valueColor = "white", keyColor = AUXILIARY_TEXT_COLOR): JSX.Element[] {
  const valueWidth = Math.max(1, width - keyWidth - 1);
  const styledLines = field.similarWords ? similarWordLines(field.similarWords, valueWidth, displayWidth)
    : field.spans ? wrapStyledText(field.spans, valueWidth, displayWidth) : null;
  if (styledLines) {
    return styledLines.map((spans, index) => {
      const keyPart = padLine(index === 0 ? `${field.key}:` : "", keyWidth);
      const content = spans.map((span) => span.text).join("");
      const remaining = Math.max(0, width - displayWidth(keyPart) - 1 - displayWidth(content));
      return <Text key={`${field.key}-${index}`}><Text color={keyColor}>{keyPart}</Text>{" "}{spans.map((span, spanIndex) => <Text key={spanIndex} color={span.translation ? AUXILIARY_TEXT_COLOR : span.highlight ? "cyan" : valueColor} italic={span.translation} bold={span.highlight}>{span.text}</Text>)}{" ".repeat(remaining)}</Text>;
    });
  }
  return wrapDetailText(field.value, valueWidth).map((chunk, index) => {
    const key = index === 0 ? `${field.key}:` : "";
    const keyPart = padLine(key, keyWidth);
    const remaining = Math.max(0, width - displayWidth(keyPart) - 1 - displayWidth(chunk));
    return <Text key={`${field.key}-${index}`}><Text color={keyColor}>{keyPart}</Text>{" "}<Text color={valueColor}>{chunk}</Text>{" ".repeat(remaining)}</Text>;
  });
}

export function EntryDetails({ workbook, entry, tagTypes, width, showVocabulary = false, editor, onChange, maxRows }: {
  workbook: WorkbookRow; entry: EntryRow | null; tagTypes: TagType[]; width: number;
  showVocabulary?: boolean; editor?: DetailEditorState; onChange?: (value: string) => void;
  /** Rows available, including the scroll indicator. */
  maxRows: number;
}): JSX.Element {
  const displayedEntry = editor ? {
    ...entry, vocabulary: editor.draft.vocabulary, meanings: editor.draft.meanings, attributes: editor.draft.attributes,
    tags: tagTypes.flatMap((type) => type.tags).filter((tag) => editor.draft.tagIds.includes(tag.id)),
  } : entry;
  if (!displayedEntry) return <Box />;
  const sections = buildDetailSections(workbook, displayedEntry, tagTypes);
  const statusFields = buildReviewFields(entry);
  const editRows = detailEditRows(workbook, tagTypes);
  const selectedRow = editor ? editRows[editor.selected] : null;
  const fields = [...sections.meanings, ...sections.attributes, ...statusFields];
  const labels = [...fields.map((field) => field.key), ...(showVocabulary ? [workbook.vocabularyLabel] : []), ...(editor ? tagTypes.map((type) => type.name) : [])];
  const reviewKeyWidth = Math.max(...statusFields.map((field) => displayWidth(`${field.key}:`)));
  const keyWidth = Math.min(Math.max(12, ...labels.map((label) => displayWidth(`${editor ? "> *" : ""}${label}:`))), Math.max(1, Math.min(width - 2, Math.max(reviewKeyWidth, Math.floor(width * 0.4)))));
  const lines: Array<{ id: string; element: JSX.Element; selected?: boolean }> = [];
  function line(id: string, element: JSX.Element, selected = false): void { lines.push({ id, element, selected }); }
  function blank(id: string): void { line(id, <Text>{padLine("", width)}</Text>); }
  function heading(id: string, label: string): void { blank(`${id}-space`); line(id, <Text color="cyan" bold>{padLine(label, width)}</Text>); }
  function fieldLines(id: string, field: DetailField, row?: DetailEditRow, valueColor = "white"): void {
    const changed = Boolean(editor && row && detailRowChanged(editor, row, tagTypes));
    const selected = Boolean(editor && row && row.id === selectedRow?.id);
    const keyColor = selected ? SELECTED_TEXT_COLOR : changed ? YELLOW_TIER_COLOR : AUXILIARY_TEXT_COLOR;
    const label = `${editor && row ? `${selected ? "> " : "  "}${changed ? "*" : " "}` : ""}${field.key}`;
    if (selected && row && row.kind !== "tags" && editor && onChange) {
      line(id, <CaretInputLine prefix={`${padLine(`${label}:`, keyWidth)} `} value={detailRowValue(editor, row)} onChange={onChange} width={width} color={SELECTED_TEXT_COLOR} prefixColor={SELECTED_TEXT_COLOR} inputKey={`${entry?.id ?? "new"}-${row.id}`} />, true);
    } else if (selected) {
      line(id, <Text color={SELECTED_TEXT_COLOR}>{padLine(`${label}:`, keyWidth)}{" "}{padLine(truncate(field.value, Math.max(1, width - keyWidth - 1)), Math.max(1, width - keyWidth - 1))}</Text>, true);
    } else {
      const displayField = editor ? { ...field, spans: undefined } : field;
      detailFieldLines({ ...displayField, key: label }, width, keyWidth, valueColor, keyColor).forEach((element, index) => line(`${id}-${index}`, element));
    }
  }
  wrapDetailText(entry?.vocabulary ?? "New Vocabulary", Math.max(1, width - 2)).forEach((text, index) => line(`title-${index}`, <Text color="cyan" bold>{centerLine(text, width)}</Text>));
  blank("title-space");
  if (showVocabulary) {
    line("vocabulary-heading", <Text color="cyan" bold>{padLine("Vocabulary", width)}</Text>);
    fieldLines("vocabulary", { key: workbook.vocabularyLabel, value: displayedEntry.vocabulary || "—" }, editRows[0]);
    blank("vocabulary-space");
  }
  if (sections.meanings.length) {
    line("meanings", <Text color="cyan" bold>{padLine("Meanings", width)}</Text>);
    sections.meanings.forEach((field, index) => fieldLines(`meaning-${index}`, field, editRows.find((row) => row.kind === "meaning" && row.index === index)));
  }
  if (sections.attributes.length) {
    heading("attributes", "Attributes");
    const attributeRows = editRows.filter((row) => row.kind === "attribute");
    sections.attributes.forEach((field, index) => fieldLines(`attribute-${index}`, field, attributeRows[index]));
  }
  const tagGroups = editor ? tagTypes.map((type) => ({ typeId: type.id, typeName: type.name, tagNames: type.tags.filter((tag) => editor.draft.tagIds.includes(tag.id)).map((tag) => tag.name) })) : sections.tags;
  if (tagGroups.length) {
    heading("tags", "Tags");
    tagGroups.forEach((group) => fieldLines(`tags-${group.typeId}`, { key: group.typeName, value: group.tagNames.map((name) => `[${name}]`).join(" ") || "—" }, editRows.find((row) => row.kind === "tags" && row.typeId === group.typeId), TAG_BADGE_COLOR));
  }
  heading("review", "Review");
  statusFields.forEach((field, index) => fieldLines(`review-${index}`, field, undefined, field.key === "Tier" ? tierColor(entry ?? { tier: "gray", starred: false }) : "white"));
  blank("end-space");
  if (!editor) return <Box flexDirection="column"><ScrollRows rows={lines} maxRows={maxRows} width={width} /></Box>;
  const viewport = Math.max(1, maxRows - 1);
  const focusedLine = Math.max(0, lines.findIndex((item) => item.selected));
  const firstLine = firstVisibleIndex(lines.length, focusedLine, viewport);
  return <Box flexDirection="column">
    {lines.slice(firstLine, firstLine + viewport).map((item) => <React.Fragment key={item.id}>{item.element}</React.Fragment>)}
    <Text color={AUXILIARY_TEXT_COLOR}>{padLine(moreIndicator(firstLine, viewport, lines.length), width)}</Text>
  </Box>;
}
