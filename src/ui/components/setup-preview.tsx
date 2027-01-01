import { useMemo } from "react";
import { Text } from "ink";
import type { MetadataAttribute } from "../../data/db.js";
import type { WorkbookSetup } from "../../domain/workbook-setup.js";
import { setupParts } from "../display/new-workbook-display.js";
import { padLine } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, TAG_BADGE_COLOR } from "../theme.js";
import { buildTableLayout, VocabularyTableBorder, VocabularyTableHeader } from "./vocabulary-table.js";

const PART_WIDTH = 26;
const SPACIOUS_ROWS = 13;
const FIXED_ROWS = 5; // Two headings and the table.

/** What a workbook with this setup looks like: the columns of its list, and the parts of every word. */
export function SetupPreview({ setup, width, rows }: { setup: WorkbookSetup; width: number; rows: number }): JSX.Element {
  const { vocabularyLabel, fields } = setup.attributes;
  const layout = useMemo(() => {
    const word: MetadataAttribute = { key: "vocab", role: "vocabulary", label: vocabularyLabel, languageCode: null, required: true, visible: true, displayOrder: 0 };
    return buildTableLayout([], [word, ...fields], [], width);
  }, [vocabularyLabel, fields, width]);
  const spacious = rows >= SPACIOUS_ROWS;
  return <>
    <Text color={AUXILIARY_TEXT_COLOR}>Word list</Text>
    <VocabularyTableBorder layout={layout} position="top" />
    <VocabularyTableHeader layout={layout} />
    <VocabularyTableBorder layout={layout} position="bottom" />
    {spacious ? <Text>{" "}</Text> : null}
    <Text color={AUXILIARY_TEXT_COLOR}>Every word has</Text>
    {setupParts(setup, rows - FIXED_ROWS - (spacious ? 1 : 0)).map(({ name, note, isTag }, index) => <Text key={index} wrap="truncate-end">
      {padLine(name, PART_WIDTH)}<Text color={isTag ? TAG_BADGE_COLOR : AUXILIARY_TEXT_COLOR}>{note}</Text>
    </Text>)}
  </>;
}
