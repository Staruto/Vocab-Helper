import React from "react";
import { Box, Text } from "ink";
import type { TagType, WorkbookRow } from "../../data/db.js";
import type { MeaningChoice } from "../../domain/listening.js";
import { TEST_TYPE_NAMES, type Question, type TestType } from "../../domain/questions.js";
import { fitTagBadges, visibleAssignedTagGroups } from "../../domain/tag-display.js";
import type { PracticeState } from "../../state/orchestration.js";
import { shownMeaning, shownSentence, wordProgress } from "../../state/practice-session.js";
import { answerLines, answerRows, CHOICE_ROWS, choiceLines, LISTENING_ROWS, listeningLines, pictureSize, practiceStrip, questionLayout, questionLines, questionRows, TEST_WIDTH, RIGHT_COLOR, VERDICT_WIDTH, WRONG_COLOR, type QuestionView } from "../display/practice-display.js";
import type { EntrySpan } from "../display/entry-rows.js";
import { displayWidth, padLine, rightLine, wrapSpans } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, SELECTED_TEXT_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { EntryPageRow } from "./entry-details.js";
import { HintBar, type KeyHint } from "./hint-bar.js";
import { PageTitle } from "./page-title.js";
import { PictureView } from "./picture.js";
import { CaretInputLine } from "./text-input.js";

/** Columns that the hints of an answered question need, in their short form. */
const ONE_ROW_HINT_WIDTH = 92;

/** Where the question page has its content, and how many rows its hints get. */
export function questionBox(width: number): { boxWidth: number; left: number; hintRows: number } {
  const boxWidth = Math.max(1, Math.min(TEST_WIDTH, width - 4));
  const left = Math.floor((width - boxWidth) / 2);
  // The hints may go past the page's content on the right. Narrow terminals always keep a second row for them, so nothing jumps.
  return { boxWidth, left, hintRows: width - left < ONE_ROW_HINT_WIDTH ? 2 : 1 };
}

/** One segment for each word of the test, on the question page and on the results page. */
export function PracticeStrip({ practice, width }: { practice: PracticeState; width: number }): JSX.Element {
  const asked = practice.answerShown ? -1 : practice.questions.findIndex(({ entry }) => entry.id === practice.current?.entry.id);
  return <CenteredRow spans={practiceStrip(wordProgress(practice), asked, Math.max(1, Math.min(TEST_WIDTH, width - 4)))} width={width} />;
}

export function CenteredRow({ spans, width }: { spans: EntrySpan[]; width: number }): JSX.Element {
  const used = spans.reduce((total, { text }) => total + displayWidth(text), 0);
  return <EntryPageRow spans={spans.length ? [{ text: " ".repeat(Math.max(0, Math.floor((width - used) / 2))) }, ...spans] : []} />;
}

export function BlankRows({ count }: { count: number }): JSX.Element {
  return <>{Array.from({ length: count }, (_, index) => <Text key={index}> </Text>)}</>;
}

/** The type of a question, and its task or the field that it shows. */
function kindSpans(type: TestType, field: string | undefined, pictureOnly: boolean): EntrySpan[] {
  if (pictureOnly) return [{ text: "Picture", color: SELECTED_TEXT_COLOR, bold: true }, { text: " · write the word", color: AUXILIARY_TEXT_COLOR }];
  // A field that is just called "Meaning" says it all.
  if (type === "meaning" && (!field || /meaning/i.test(field))) return [{ text: field ?? TEST_TYPE_NAMES.meaning, color: SELECTED_TEXT_COLOR, bold: true }];
  const about = { meaning: field, sentence: "fill the blank", listening: "choose the meaning" }[type];
  return [{ text: TEST_TYPE_NAMES[type], color: SELECTED_TEXT_COLOR, bold: true }, { text: ` · ${about}`, color: AUXILIARY_TEXT_COLOR }];
}

/** One question in the middle of the page. The answer appears below it, on rows that were free before. */
export function PracticeQuestion({ practice, question, choices, workbook, tagTypes, answer, onAnswerChange, message, hints }: {
  practice: PracticeState; question: Question; /** The meanings of a Listening question. */ choices: readonly MeaningChoice[];
  workbook: WorkbookRow; tagTypes: TagType[]; answer: string; onAnswerChange: (answer: string) => void;
  message: { text: string; color: string }; hints: readonly KeyHint[];
}): JSX.Element {
  const { width, height } = useTerminalSize();
  const { boxWidth, left, hintRows } = questionBox(width);
  const { entry, type } = question;
  const { feedback, answerShown, notCounted, heard, chosen } = practice;
  const isListening = type === "listening";
  const picture = question.picture ? pictureSize(height, boxWidth) : null;
  const pictureRows = picture ? picture.rows + 1 : 0; // With a blank row below it.
  const view: QuestionView = {
    workbook, entry, answerShown, picture: picture !== null, width: boxWidth, sentence: shownSentence(practice), meaningIndex: shownMeaning(practice),
    tags: fitTagBadges(visibleAssignedTagGroups(entry, tagTypes).flatMap(({ tagNames }) => tagNames), boxWidth, displayWidth).join(" "),
  };
  // The word of a Listening question, which is the first line of the answer, is in the middle of the page instead.
  const layout = isListening ? questionLayout(height, LISTENING_ROWS, hintRows, CHOICE_ROWS, answerRows(view) - 1) : questionLayout(height, pictureRows + questionRows(view, height), hintRows, 1, answerRows(view));
  const { compact, gaps } = layout;
  const prompt = isListening ? listeningLines(view, heard, layout.promptRows) : questionLines(view, layout.promptRows - pictureRows);
  const meanings = heard ? choiceLines(choices, { right: entry.id, chosen, answerShown, width: boxWidth }) : [];
  const shown = answerShown ? (isListening ? answerLines(view, layout.answerRows + 1).slice(1) : answerLines(view, layout.answerRows))
    : notCounted ? wrapSpans([{ text: notCounted, color: YELLOW_TIER_COLOR }], boxWidth).slice(0, layout.answerRows) : [];
  const [verdict, verdictColor] = feedback ? [feedback, feedback === "Correct!" ? RIGHT_COLOR : WRONG_COLOR] : [notCounted ? "Not counted" : "", YELLOW_TIER_COLOR];
  const place = practice.phase === "retry" ? `Retry round ${practice.retryNumber} · question ${practice.index + 1} of ${practice.retryRound.length}` : `Question ${practice.index + 1} of ${practice.questions.length}`;
  const kind = kindSpans(type, workbook.meaningAttributes[view.meaningIndex ?? 0]?.label, picture !== null && view.meaningIndex === null);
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
    {picture ? <Box width={width} height={pictureRows} justifyContent="center"><PictureView file={question.picture!.file} columns={picture.columns} rows={picture.rows} /></Box> : null}
    {prompt.map((spans, index) => <CenteredRow key={index} spans={spans} width={width} />)}
    <BlankRows count={layout.promptRows - pictureRows - prompt.length + gaps.beforeAnswer} />
    {rule}
    {isListening ? <Box marginLeft={left} flexDirection="column">
      {meanings.map((spans, index) => <EntryPageRow key={index} spans={spans} />)}
      <BlankRows count={CHOICE_ROWS - meanings.length} />
    </Box> : <Box marginLeft={left}>
      <CaretInputLine key={questionKey} prefix="> " value={answer} onChange={onAnswerChange} width={Math.max(1, boxWidth - VERDICT_WIDTH)} focus={feedback === null} inputKey={questionKey} />
      <Text bold color={verdictColor}>{rightLine(verdict, VERDICT_WIDTH)}</Text>
    </Box>}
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
