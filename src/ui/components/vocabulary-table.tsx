import React from "react";
import { Text } from "ink";
import { entryAttributeValue, isActiveAttribute } from "../../domain/attributes.js";
import { EntryRow, MetadataAttribute, TagType } from "../../data/db.js";
import { fitTagBadges, visibleAssignedTagGroups } from "../../domain/tag-display.js";
import { displayWidth, padLine, truncate } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, DIFF_TEXT_COLOR, FOCUS_BAR_TEXT_COLOR, LIST_TAG_COLOR, SELECTED_ROW_COLOR, SELECTED_TEXT_COLOR, selectedRowTextColor, TABLE_LINE_COLOR, tierColor, TIER_ROW_COLORS } from "../theme.js";

const TAG_SEPARATOR = ", ";
const WORKBOOK_LABEL = "Workbook";
const MIN_WORD_WIDTH = 8;
const CELL_PADDING = 2; // One space on each side.
const MAX_WORKBOOK_WIDTH = 20;

export function getPageCount(totalEntries: number, pageSize: number): number {
  return Math.max(1, Math.ceil(totalEntries / pageSize));
}

export function clampPageIndex(pageIndex: number, totalEntries: number, pageSize: number): number {
  return Math.max(0, Math.min(pageIndex, getPageCount(totalEntries, pageSize) - 1));
}

type TableColumn = Pick<MetadataAttribute, "key" | "label" | "role" | "displayOrder"> & { width: number };
/** Names by workbook ID. */
export type WorkbookNames = ReadonlyMap<number, string>;
export type VocabularyTableLayout = { /** The first column: the ID, or the workbook of each word in a list of several. */ idWidth: number; workbookNames?: WorkbookNames; columns: TableColumn[]; /** Usual width of the tags at the right end of the vocabulary column. */ tagWidth: number };

function fittingTags(entry: EntryRow, tagTypes: TagType[], width: number): string {
  const names = visibleAssignedTagGroups(entry, tagTypes).flatMap((group) => group.tagNames);
  return fitTagBadges(names, width, displayWidth, (name) => name, TAG_SEPARATOR.length).join(TAG_SEPARATOR);
}

/** Every column is equally wide, and the ID takes its space from the vocabulary column. A workbook's name needs more, so then all columns give some. Widths depend on all entries, so paging never moves a column. */
export function buildTableLayout(entries: EntryRow[], attributes: MetadataAttribute[], tagTypes: TagType[], width: number, workbookNames?: WorkbookNames): VocabularyTableLayout {
  const fields = attributes.filter((field) => field.visible && isActiveAttribute(field));
  const available = Math.max(width, 40) - (fields.length + 2); // Vertical lines around and between the columns.
  const idWidth = CELL_PADDING + (workbookNames
    ? Math.min(MAX_WORKBOOK_WIDTH, Math.floor(available / (fields.length + 1)) - CELL_PADDING, Math.max(...[WORKBOOK_LABEL, ...workbookNames.values()].map(displayWidth)))
    : `#${entries.reduce((highest, entry) => Math.max(highest, entry.id), 0)}`.length);
  const share = workbookNames ? Math.floor((available - idWidth) / fields.length) : Math.floor(available / fields.length) - idWidth;
  const wordWidth = fields.length === 1 ? available - idWidth : Math.max(MIN_WORD_WIDTH + CELL_PADDING, share);
  const otherWidth = Math.max(CELL_PADDING + 1, Math.floor((available - idWidth - wordWidth) / Math.max(1, fields.length - 1)));
  const columns = fields.map(({ key, label, role, displayOrder }) => ({ key, label, role, displayOrder, width: key === "vocab" ? wordWidth : otherWidth }));
  columns[columns.length - 1].width += Math.max(0, available - idWidth - columns.reduce((total, column) => total + column.width, 0));
  // A few entries with many tags should not push every other tag away from the right end.
  const tagWidths = entries.map((entry) => displayWidth(fittingTags(entry, tagTypes, Infinity))).sort((a, b) => a - b);
  const usualTags = tagWidths[Math.floor(tagWidths.length * 0.95)] ?? 0;
  return { idWidth, workbookNames, columns, tagWidth: Math.max(0, Math.min(usualTags, wordWidth - CELL_PADDING - MIN_WORD_WIDTH - 1)) };
}

/** Text with the parts that match the search highlighted. */
function MatchedText({ text, query, color }: { text: string; query: string; color?: string }): JSX.Element {
  const searched = text.toLocaleLowerCase();
  const target = query.toLocaleLowerCase();
  const parts: JSX.Element[] = [];
  let start = 0;
  // Lowercasing can change the length of some letters, and then the positions would not line up.
  if (target && searched.length === text.length) {
    for (let match = searched.indexOf(target); match >= 0; match = searched.indexOf(target, start)) {
      const end = match + target.length;
      parts.push(<React.Fragment key={match}>{text.slice(start, match)}<Text color={FOCUS_BAR_TEXT_COLOR} backgroundColor={ACCENT_COLOR}>{text.slice(match, end)}</Text></React.Fragment>);
      start = end;
    }
  }
  return <Text color={color}>{parts}{text.slice(start)}</Text>;
}

const pad = (used: number, width: number): string => " ".repeat(Math.max(0, width - used));

export function VocabularyTableBorder({ layout, position }: { layout: VocabularyTableLayout; position: "top" | "middle" | "bottom" }): JSX.Element {
  const [left, joint, right] = position === "top" ? "┌┬┐" : position === "middle" ? "├┼┤" : "└┴┘";
  const lines = [layout.idWidth, ...layout.columns.map((column) => column.width)].map((width) => "─".repeat(width));
  return <Text color={TABLE_LINE_COLOR} wrap="truncate">{left}{lines.join(joint)}{right}</Text>;
}

export function VocabularyTableHeader({ layout }: { layout: VocabularyTableLayout }): JSX.Element {
  const cells = [{ key: "id", label: layout.workbookNames ? WORKBOOK_LABEL : "ID", width: layout.idWidth }, ...layout.columns];
  return <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate">
    {cells.map(({ key, label, width }) => {
      const text = truncate(label, width - CELL_PADDING);
      return <React.Fragment key={key}><Text color={TABLE_LINE_COLOR}>│</Text> {text}{pad(displayWidth(text), width - 1)}</React.Fragment>;
    })}
    <Text color={TABLE_LINE_COLOR}>│</Text>
  </Text>;
}

type VocabularyTableRowProps = {
  /** The open workbook. Words of others stand out. */
  workbookId: number;
  entry: EntryRow; layout: VocabularyTableLayout; tagTypes: TagType[]; query: string; selected: boolean;
  tierColors: boolean; tierSelection: boolean; showStar: boolean; showReviewMark: boolean;
};

export function VocabularyTableRow({ workbookId, entry, layout, tagTypes, query, selected, tierColors, tierSelection, showStar, showReviewMark }: VocabularyTableRowProps): JSX.Element {
  const rowColor = (color: string): string | undefined => selected ? selectedRowTextColor(color) : color;
  const line = <Text color={rowColor(TABLE_LINE_COLOR)}>│</Text>;
  // The tier is either the background of the selected row, or the color of its word on violet.
  const tierRow = selected && tierColors && tierSelection;
  const background = tierRow ? TIER_ROW_COLORS[entry.tier] : selected ? SELECTED_ROW_COLOR : undefined;
  const wordColor = tierRow ? DIFF_TEXT_COLOR : tierColors ? rowColor(tierColor(entry)) : selected ? SELECTED_TEXT_COLOR : undefined;
  const wordCell = (width: number): JSX.Element => {
    const mark = entry.reviewSoon && showReviewMark ? " △" : entry.starred && showStar ? " ★" : "";
    const labelWidth = displayWidth(entry.vocabulary + mark);
    const tags = fittingTags(entry, tagTypes, width - Math.min(labelWidth, MIN_WORD_WIDTH) - 1);
    // Tags line up in their own column, and move right only to make room for a long word.
    const tagStart = tags ? Math.min(Math.max(width - layout.tagWidth, labelWidth + 1), width - displayWidth(tags)) : width + 1;
    const word = truncate(entry.vocabulary, tagStart - 1 - displayWidth(mark));
    return <>
      <Text bold={selected}><MatchedText text={word} query={query} color={wordColor} /></Text>
      <Text color={wordColor}>{mark}</Text>
      {pad(displayWidth(word + mark), tags ? tagStart : width)}
      {tags ? <><MatchedText text={tags} query={query} color={rowColor(LIST_TAG_COLOR)} />{pad(tagStart + displayWidth(tags), width)}</> : null}
    </>;
  };
  const place = layout.workbookNames ? layout.workbookNames.get(entry.workbookId) ?? "" : `#${entry.id}`;
  return <Text wrap="truncate" backgroundColor={background}>
    {line} <Text color={entry.workbookId === workbookId ? rowColor(AUXILIARY_TEXT_COLOR) : ACCENT_COLOR}>{padLine(place, layout.idWidth - CELL_PADDING, "middle")} </Text>
    {layout.columns.map((column) => {
      const width = column.width - CELL_PADDING;
      if (column.key === "vocab") return <React.Fragment key={column.key}>{line} {wordCell(width)} </React.Fragment>;
      const text = truncate(entryAttributeValue(entry, column), width);
      return <React.Fragment key={column.key}>{line} <MatchedText text={text} query={query} />{pad(displayWidth(text), width + 1)}</React.Fragment>;
    })}
    {line}
  </Text>;
}
