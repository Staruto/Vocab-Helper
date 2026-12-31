import React from "react";
import { Box, Text } from "ink";
import type { TagType, WorkbookRow } from "../../data/db.js";
import { fitTagBadges, visibleAssignedTagGroups } from "../../domain/tag-display.js";
import type { PracticeState } from "../../state/orchestration.js";
import { firstAnswers } from "../../state/practice-session.js";
import { answerLines, practiceStrip, promptLines, questionLayout, QUESTION_WIDTH, RIGHT_COLOR, WRONG_COLOR } from "../display/practice-display.js";
import type { EntrySpan } from "../display/entry-rows.js";
import { displayWidth, padLine, rightLine } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, SELECTED_TEXT_COLOR, TAG_BADGE_COLOR } from "../theme.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { EntryPageRow } from "./entry-details.js";
import { HintBar, type KeyHint } from "./hint-bar.js";
import { PageTitle } from "./page-title.js";
import { CaretInputLine } from "./text-input.js";

const VERDICT_WIDTH = 12;
/** Columns that the hints of an answered question need, in their short form. */
const ONE_ROW_HINT_WIDTH = 92;

/** One segment for each word of the test, on the question page and on the results page. */
export function PracticeStrip({ practice, width }: { practice: PracticeState; width: number }): JSX.Element {
  const asked = practice.answerShown ? -1 : practice.candidates.findIndex(({ id }) => id === practice.currentEntry?.id);
  return <CenteredRow spans={practiceStrip(firstAnswers(practice), asked, Math.max(1, Math.min(QUESTION_WIDTH, width - 4)))} width={width} />;
}

export function CenteredRow({ spans, width }: { spans: EntrySpan[]; width: number }): JSX.Element {
  const used = spans.reduce((total, { text }) => total + displayWidth(text), 0);
  return <EntryPageRow spans={spans.length ? [{ text: " ".repeat(Math.max(0, Math.floor((width - used) / 2))) }, ...spans] : []} />;
}

export function BlankRows({ count }: { count: number }): JSX.Element {
  return <>{Array.from({ length: count }, (_, index) => <Text key={index}> </Text>)}</>;
}

function kindSpans(label: string | undefined): EntrySpan[] {
  // A field that is just called "Meaning" says it all.
  if (!label || /meaning/i.test(label)) return [{ text: label ?? "Meaning", color: SELECTED_TEXT_COLOR, bold: true }];
  return [{ text: "Meaning", color: SELECTED_TEXT_COLOR, bold: true }, { text: ` · ${label}`, color: AUXILIARY_TEXT_COLOR }];
}

/** One question in the middle of the page. The answer appears below it, on rows that were free before. */
export function PracticeQuestion({ practice, workbook, tagTypes, answer, onAnswerChange, message, hints }: {
  practice: PracticeState; workbook: WorkbookRow; tagTypes: TagType[]; answer: string; onAnswerChange: (answer: string) => void;
  message: { text: string; color: string }; hints: readonly KeyHint[];
}): JSX.Element {
  const { width, height } = useTerminalSize();
  const boxWidth = Math.max(1, Math.min(QUESTION_WIDTH, width - 4));
  const left = Math.floor((width - boxWidth) / 2);
  const entry = practice.currentEntry;
  const { meaningIndex, feedback, answerShown } = practice;
  const badges = entry ? fitTagBadges(visibleAssignedTagGroups(entry, tagTypes).flatMap(({ tagNames }) => tagNames), boxWidth, displayWidth) : [];
  const meaning = entry?.meanings[meaningIndex]?.trim() || "-";
  // The hints may go past the page's content on the right. Narrow terminals always keep a second row for them, so nothing jumps.
  const hintRows = width - left < ONE_ROW_HINT_WIDTH ? 2 : 1;
  const layout = questionLayout(height, promptLines(meaning, boxWidth, height).length + (badges.length ? 1 : 0), hintRows);
  const { compact, gaps } = layout;
  // The meaning goes before the tags when rows are short.
  const prompt = promptLines(meaning, boxWidth, layout.promptRows);
  const tags = prompt.length < layout.promptRows ? badges : [];
  const shown = entry && answerShown ? answerLines({ workbook, entry, meaningIndex, width: boxWidth, maxRows: layout.answerRows }) : [];
  const place = practice.phase === "retry" ? `Retry round ${practice.retryNumber} · question ${practice.index + 1} of ${practice.retryRound.length}` : `Question ${practice.index + 1} of ${practice.candidates.length}`;
  const kind = kindSpans(workbook.meaningAttributes[meaningIndex]?.label);
  const questionKey = `${practice.phase}-${practice.index}-${practice.retryNumber}`;
  const rule = <Text color={ACCENT_COLOR}>{" ".repeat(left)}{"─".repeat(boxWidth)}</Text>;

  return <Box flexDirection="column">
    <BlankRows count={layout.topRows} />
    <PageTitle text={`Test - ${workbook.name}`} width={width} />
    <BlankRows count={gaps.title} />
    <PracticeStrip practice={practice} width={width} />
    {compact ? <CenteredRow spans={[{ text: `${place}   `, color: AUXILIARY_TEXT_COLOR }, ...kind]} width={width} /> : <>
      <CenteredRow spans={[{ text: place, color: AUXILIARY_TEXT_COLOR }]} width={width} />
      <BlankRows count={gaps.progress} />
      <CenteredRow spans={kind} width={width} />
    </>}
    <BlankRows count={gaps.kind} />
    {prompt.map((spans, index) => <CenteredRow key={index} spans={spans} width={width} />)}
    {tags.length ? <CenteredRow spans={[{ text: tags.join(" "), color: TAG_BADGE_COLOR }]} width={width} /> : null}
    <BlankRows count={layout.promptRows - prompt.length - (tags.length ? 1 : 0) + gaps.beforeAnswer} />
    {rule}
    <Box marginLeft={left}>
      <CaretInputLine key={questionKey} prefix="> " value={answer} onChange={onAnswerChange} width={Math.max(1, boxWidth - VERDICT_WIDTH)} focus={feedback === null} inputKey={questionKey} />
      <Text bold color={feedback === "Correct!" ? RIGHT_COLOR : WRONG_COLOR}>{rightLine(feedback ?? "", VERDICT_WIDTH)}</Text>
    </Box>
    {rule}
    <BlankRows count={gaps.afterAnswer} />
    <Box marginLeft={left} flexDirection="column">
      {shown.map((spans, index) => <EntryPageRow key={index} spans={spans} />)}
      <BlankRows count={layout.answerRows - shown.length} />
      <Text color={message.color}>{padLine(message.text, boxWidth)}</Text>
    </Box>
    <HintBar hints={hints} width={width} indent={left} rows={layout.hintRows} />
  </Box>;
}
