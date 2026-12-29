import React from "react";
import { Text } from "ink";
import { entryAttributeValue, isActiveAttribute } from "../../domain/attributes.js";
import { EntryRow, MetadataAttribute, TagType } from "../../data/db.js";
import { fitTagBadges, visibleAssignedTagGroups } from "../../domain/tag-display.js";
import { displayWidth, sliceToWidth } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, FOCUS_BAR_TEXT_COLOR, LIST_TAG_COLOR, TABLE_LINE_COLOR, tierColor } from "../theme.js";

const TAG_SEPARATOR = ", ";
const MIN_WORD_WIDTH = 8;
const CELL_PADDING = 2; // One space on each side.

export function getPageCount(totalEntries: number, pageSize: number): number {
  return Math.max(1, Math.ceil(totalEntries / pageSize));
}

export function clampPageIndex(pageIndex: number, totalEntries: number, pageSize: number): number {
  return Math.max(0, Math.min(pageIndex, getPageCount(totalEntries, pageSize) - 1));
}

type TableColumn = Pick<MetadataAttribute, "key" | "label" | "role" | "displayOrder"> & { width: number };
export type VocabularyTableLayout = { idWidth: number; columns: TableColumn[]; /** Usual width of the tags at the right end of the vocabulary column. */ tagWidth: number };

function fittingTags(entry: EntryRow, tagTypes: TagType[], width: number): string {
  const names = visibleAssignedTagGroups(entry, tagTypes).flatMap((group) => group.tagNames);
  return fitTagBadges(names, width, displayWidth, (name) => name, TAG_SEPARATOR.length).join(TAG_SEPARATOR);
}

/** Every column is equally wide, and the ID takes its space from the vocabulary column. Widths depend on all entries, so paging never moves a column. */
export function buildTableLayout(entries: EntryRow[], attributes: MetadataAttribute[], tagTypes: TagType[], width: number): VocabularyTableLayout {
  const fields = attributes.filter((field) => field.visible && isActiveAttribute(field));
  const idWidth = `#${entries.reduce((highest, entry) => Math.max(highest, entry.id), 0)}`.length + CELL_PADDING;
  const available = Math.max(width, 40) - (fields.length + 2); // Vertical lines around and between the columns.
  const share = Math.floor(available / fields.length);
  const wordWidth = fields.length === 1 ? available - idWidth : Math.max(MIN_WORD_WIDTH + CELL_PADDING, share - idWidth);
  const otherWidth = Math.max(CELL_PADDING + 1, Math.floor((available - idWidth - wordWidth) / Math.max(1, fields.length - 1)));
  const columns = fields.map(({ key, label, role, displayOrder }) => ({ key, label, role, displayOrder, width: key === "vocab" ? wordWidth : otherWidth }));
  columns[columns.length - 1].width += Math.max(0, available - idWidth - columns.reduce((total, column) => total + column.width, 0));
  // A few entries with many tags should not push every other tag away from the right end.
  const tagWidths = entries.map((entry) => displayWidth(fittingTags(entry, tagTypes, Infinity))).sort((a, b) => a - b);
  const usualTags = tagWidths[Math.floor(tagWidths.length * 0.95)] ?? 0;
  return { idWidth, columns, tagWidth: Math.max(0, Math.min(usualTags, wordWidth - CELL_PADDING - MIN_WORD_WIDTH - 1)) };
}

function clip(text: string, width: number): string {
  if (displayWidth(text) <= width) return text;
  return width > 0 ? `${sliceToWidth(text, width - 1)}…` : "";
}

/** Text with the parts that match the search highlighted. */
function MatchedText({ text, query, selected, color }: { text: string; query: string; selected: boolean; color?: string }): JSX.Element {
  const searched = text.toLocaleLowerCase();
  const target = query.toLocaleLowerCase();
  const parts: JSX.Element[] = [];
  let start = 0;
  // Lowercasing can change the length of some letters, and then the positions would not line up.
  if (target && searched.length === text.length) {
    for (let match = searched.indexOf(target); match >= 0; match = searched.indexOf(target, start)) {
      const end = match + target.length;
      // The selected row is inverse, which swaps these colors.
      parts.push(<React.Fragment key={match}>{text.slice(start, match)}<Text color={FOCUS_BAR_TEXT_COLOR} backgroundColor={selected ? "white" : ACCENT_COLOR}>{text.slice(match, end)}</Text></React.Fragment>);
      start = end;
    }
  }
  return <Text color={selected ? undefined : color}>{parts}{text.slice(start)}</Text>;
}

const pad = (used: number, width: number): string => " ".repeat(Math.max(0, width - used));

export function VocabularyTableBorder({ layout, position }: { layout: VocabularyTableLayout; position: "top" | "middle" | "bottom" }): JSX.Element {
  const [left, joint, right] = position === "top" ? "┌┬┐" : position === "middle" ? "├┼┤" : "└┴┘";
  const lines = [layout.idWidth, ...layout.columns.map((column) => column.width)].map((width) => "─".repeat(width));
  return <Text color={TABLE_LINE_COLOR} wrap="truncate">{left}{lines.join(joint)}{right}</Text>;
}

export function VocabularyTableHeader({ layout }: { layout: VocabularyTableLayout }): JSX.Element {
  const cells = [{ key: "id", label: "ID", width: layout.idWidth }, ...layout.columns];
  return <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate">
    {cells.map(({ key, label, width }) => {
      const text = clip(label, width - CELL_PADDING);
      return <React.Fragment key={key}><Text color={TABLE_LINE_COLOR}>│</Text> {text}{pad(displayWidth(text), width - 1)}</React.Fragment>;
    })}
    <Text color={TABLE_LINE_COLOR}>│</Text>
  </Text>;
}

type VocabularyTableRowProps = {
  entry: EntryRow; layout: VocabularyTableLayout; tagTypes: TagType[]; query: string; selected: boolean;
  tierColors: boolean; tierSelection: boolean; showStar: boolean; showReviewMark: boolean;
};

export function VocabularyTableRow({ entry, layout, tagTypes, query, selected, tierColors, tierSelection, showStar, showReviewMark }: VocabularyTableRowProps): JSX.Element {
  const line = <Text color={selected ? undefined : TABLE_LINE_COLOR}>│</Text>;
  const bar = selected && tierColors && tierSelection;
  const wordCell = (width: number): JSX.Element => {
    const mark = entry.reviewSoon && showReviewMark ? " △" : entry.starred && showStar ? " ★" : "";
    const labelWidth = displayWidth(entry.vocabulary + mark);
    const tags = fittingTags(entry, tagTypes, width - Math.min(labelWidth, MIN_WORD_WIDTH) - 1);
    // Tags line up in their own column, and move right only to make room for a long word.
    const tagStart = tags ? Math.min(Math.max(width - layout.tagWidth, labelWidth + 1), width - displayWidth(tags)) : width + 1;
    const word = clip(entry.vocabulary, tagStart - 1 - displayWidth(mark));
    return <>
      <MatchedText text={word} query={query} selected={selected} color={tierColors ? tierColor(entry) : undefined} />
      <Text color={selected || !tierColors ? undefined : tierColor(entry)}>{mark}</Text>
      {pad(displayWidth(word + mark), tags ? tagStart : width)}
      {tags ? <><MatchedText text={tags} query={query} selected={selected} color={LIST_TAG_COLOR} />{pad(tagStart + displayWidth(tags), width)}</> : null}
    </>;
  };
  // ANSI inverse swaps these colors, so a selected row's text color becomes its bar.
  return <Text wrap="truncate" inverse={selected} color={bar ? tierColor(entry) : undefined} backgroundColor={bar ? FOCUS_BAR_TEXT_COLOR : undefined}>
    {line} <Text color={selected ? undefined : AUXILIARY_TEXT_COLOR}>{`#${entry.id}`.padEnd(layout.idWidth - 1)}</Text>
    {layout.columns.map((column) => {
      const width = column.width - CELL_PADDING;
      if (column.key === "vocab") return <React.Fragment key={column.key}>{line} {wordCell(width)} </React.Fragment>;
      const text = clip(entryAttributeValue(entry, column), width);
      return <React.Fragment key={column.key}>{line} <MatchedText text={text} query={query} selected={selected} />{pad(displayWidth(text), width + 1)}</React.Fragment>;
    })}
    {line}
  </Text>;
}
