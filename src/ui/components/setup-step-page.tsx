import type { ReactNode } from "react";
import { Box, Text } from "ink";
import { HINT_ROWS, SETUP_STEPS, type NewWorkbookLayout, type SetupStep } from "../display/new-workbook-display.js";
import type { EntrySpan } from "../display/entry-rows.js";
import { AUXILIARY_TEXT_COLOR, SELECTED_TEXT_COLOR, SHOWN_TEXT_COLOR, TABLE_LINE_COLOR } from "../theme.js";
import { HintBar, type KeyHint } from "./hint-bar.js";
import { PageTitle } from "./page-title.js";
import { BlankRows, CenteredRow } from "./practice-question.js";
import { rowMarker, SettingLines, type SettingLine } from "./setting-rows.js";

const INDENT = rowMarker(false).length;

/** The pages of a new workbook: the ones before `reached` are checked, and a skipped one has a dash. */
function trailSpans(step: SetupStep, reached: number, skipped: SetupStep | null, showAll: boolean): EntrySpan[] {
  if (!showAll) return [{ text: `Step ${SETUP_STEPS.indexOf(step) + 1} of ${SETUP_STEPS.length} · `, color: AUXILIARY_TEXT_COLOR }, { text: step, color: SELECTED_TEXT_COLOR, bold: true }];
  return SETUP_STEPS.flatMap((name, index): EntrySpan[] => {
    const passed = index < reached, line: EntrySpan[] = index ? [{ text: " ── ", color: TABLE_LINE_COLOR }] : [];
    if (name === step) return [...line, { text: name, color: SELECTED_TEXT_COLOR, bold: true }];
    if (passed && name === skipped) return [...line, { text: `${name} –`, color: AUXILIARY_TEXT_COLOR }];
    return [...line, passed ? { text: `${name} ✓`, color: SHOWN_TEXT_COLOR } : { text: name, color: AUXILIARY_TEXT_COLOR }];
  });
}

/** One page of a new workbook: a question, the list that answers it, and a preview beside it on wide terminals. */
export function SetupStepPage({ layout, width, step, reached, skipped, question, about, lines, note, noteColor = AUXILIARY_TEXT_COLOR, hints, preview }: {
  layout: NewWorkbookLayout; width: number; step: SetupStep; /** How many pages have been passed. */ reached: number; /** A page with nothing to choose. */ skipped: SetupStep | null;
  question: string; /** Left out on short terminals. */ about: string; lines: SettingLine[]; note: string; noteColor?: string; hints: readonly KeyHint[];
  /** Left out when the page has nothing to show there. */ preview?: ReactNode;
}): JSX.Element {
  const { compact, left, listWidth, listRows, noteRows, rows, dividerWidth, previewWidth } = layout;
  const indent = " ".repeat(INDENT);
  return <Box flexDirection="column">
    <BlankRows count={layout.topRows} />
    <PageTitle text="New workbook" width={width} />
    {compact ? null : <Text>{" "}</Text>}
    <CenteredRow spans={trailSpans(step, reached, skipped, layout.showTrail)} width={width} />
    <BlankRows count={layout.gapRows} />
    <Box marginLeft={left} height={rows}>
      <Box width={listWidth} flexDirection="column">
        <Text bold color="white" wrap="truncate-end">{indent}{question}</Text>
        {compact ? null : <><Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{indent}{about}</Text><Text>{" "}</Text></>}
        <Box height={listRows + 1} flexDirection="column"><SettingLines lines={lines} viewport={listRows} indent={INDENT} /></Box>
        <Box height={noteRows} paddingLeft={INDENT} overflow="hidden"><Text color={noteColor}>{note || " "}</Text></Box>
      </Box>
      {preview && previewWidth ? <>
        <Box width={dividerWidth} paddingLeft={2}><Text color={TABLE_LINE_COLOR}>{Array.from({ length: rows - noteRows + 1 }, () => "│").join("\n")}</Text></Box>
        <Box width={previewWidth} flexDirection="column">{preview}</Box>
      </> : null}
    </Box>
    <HintBar hints={hints} width={width} indent={left + INDENT} rows={HINT_ROWS} />
  </Box>;
}
