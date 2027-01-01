import { Box, Text } from "ink";
import type { EntryPage, EntrySpan } from "../display/entry-rows.js";
import { centerLine, displayWidth, padLine, truncate, wrapText } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, SELECTED_ROW_COLOR, SELECTED_TEXT_COLOR, TITLE_COLOR } from "../theme.js";
import { PageTitle } from "./page-title.js";
import { ScrollRows } from "./scroll-rows.js";

/** Columns that a word beside the title needs to be recognized. With fewer, the neighbors get a row of their own. */
const MIN_NEIGHBOR_WIDTH = 8;

type Title = { vocabulary: string; /** Where the word is, when that is not the list the reader came from. */ note?: string; /** The words before and after it, on a page that can move to them. */ neighbors?: readonly [previous: string, next: string] };

function titleRows({ vocabulary, note, neighbors }: Title, width: number): JSX.Element[] {
  const noteText = note ? `  ${note}` : "";
  const titleWidth = displayWidth(vocabulary + noteText);
  const left = Math.floor((width - titleWidth) / 2);
  if (neighbors && left - 2 >= MIN_NEIGHBOR_WIDTH) {
    const next = truncate(neighbors[1], left - 2);
    return [<Text key="title">
      <Text color={AUXILIARY_TEXT_COLOR}>{padLine(truncate(neighbors[0], left - 2), left)}</Text>
      <Text color={TITLE_COLOR} bold>{vocabulary}</Text>
      <Text color={AUXILIARY_TEXT_COLOR}>{noteText}{" ".repeat(width - left - titleWidth - displayWidth(next))}{next}</Text>
    </Text>];
  }
  const half = Math.max(1, Math.floor(width / 2) - 1);
  const next = neighbors ? truncate(neighbors[1], half) : "";
  return [
    ...(neighbors ? [<Text key="neighbors" color={AUXILIARY_TEXT_COLOR}>{padLine(truncate(neighbors[0], half), width - displayWidth(next))}{next}</Text>] : []),
    ...wrapText(vocabulary, width).map((line, index) => <PageTitle key={index} text={line} width={width} />),
    ...(note ? [<Text key="note" color={AUXILIARY_TEXT_COLOR}>{centerLine(note, width)}</Text>] : []),
  ];
}

function SpanText({ span, selectedLink }: { span: EntrySpan; selectedLink: number | null | undefined }): JSX.Element {
  const linked = selectedLink !== undefined && span.link !== undefined;
  const selected = linked && span.link === selectedLink;
  return <Text color={selected ? SELECTED_TEXT_COLOR : span.color} backgroundColor={selected ? SELECTED_ROW_COLOR : span.background} bold={span.bold} italic={span.italic} underline={linked}>{span.text}</Text>;
}

/** One row of an entry's page. Links are only underlined where `selectedLink` is given. */
export function EntryPageRow({ spans, selectedLink }: { spans: EntrySpan[]; selectedLink?: number | null }): JSX.Element {
  return <Text wrap="truncate-end">{spans.length ? spans.map((span, index) => <SpanText key={index} span={span} selectedLink={selectedLink} />) : " "}</Text>;
}

/** An entry as it is read: its title, then what `buildEntryPage` made of its fields. */
export function EntryDetails({ title, page, width, maxRows, selectedLink }: {
  title: Title; page: EntryPage; width: number; /** Rows available, including the title and the scroll indicator. */ maxRows: number;
  /** The linked word that Enter opens, or null for none. Leave it out where links cannot be opened; they are then not underlined. */
  selectedLink?: number | null;
}): JSX.Element {
  const heading = titleRows(title, width);
  const rows = [...page.rows, []].map((spans, index) => ({ id: String(index), element: <EntryPageRow spans={spans} selectedLink={selectedLink} /> }));
  const focusedRow = selectedLink == null ? undefined : page.rows.findIndex((spans) => spans.some(({ link }) => link === selectedLink));
  return <Box flexDirection="column">
    {heading}
    <Text> </Text>
    <ScrollRows rows={rows} maxRows={Math.max(1, maxRows - heading.length - 1)} width={width} focusedRow={focusedRow} />
  </Box>;
}
