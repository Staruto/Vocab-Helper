import { useMemo, useState } from "react";
import { Box, Text, useInput } from "ink";
import type { TagType, WorkbookRow } from "../../data/db.js";
import { presetValue } from "../../domain/attributes.js";
import { TEST_TYPE_NAMES, type Question } from "../../domain/questions.js";
import { shownReading } from "../../domain/related-words.js";
import type { PracticeState } from "../../state/orchestration.js";
import type { TtsProvider } from "../../tts/tts.js";
import { comesBack, missedColumns, resultsLayout, TEST_WIDTH, typeScores } from "../display/practice-display.js";
import { buildWorkbookProgress, countWords } from "../display/workbook-display.js";
import { playHints } from "../entry-hints.js";
import { backend } from "../services.js";
import { padLine, truncate } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, SELECTED_ROW_COLOR, SELECTED_TEXT_COLOR, selectedRowTextColor, TABLE_LINE_COLOR, tierColor } from "../theme.js";
import { useTerminalSize } from "../use-terminal-size.js";
import type { TtsPlayback } from "../use-tts-playback.js";
import { firstVisibleIndex, moreIndicator } from "../viewport.js";
import { HintBar } from "./hint-bar.js";
import { PageTitle } from "./page-title.js";
import { PracticeDetails } from "./practice-details.js";
import { BlankRows, CenteredRow, PracticeStrip } from "./practice-question.js";
import { ProgressText } from "./progress-text.js";
import { SCORE_BAR_WIDTH, SCORE_LABEL_WIDTH, TypeScoreText } from "./type-score-text.js";

const marker = (selected: boolean): string => selected ? " > " : "   ";
/** Fits a column, with a space before the next one. */
const cell = (text: string, width: number): string => padLine(truncate(text, width - 1), width);

/** A missed word, in the color of the tier that it has after the test. */
function MissedRow({ question: { entry, type }, reading, columns, selected, tierColors }: {
  question: Question; reading: string; columns: ReturnType<typeof missedColumns>; selected: boolean; tierColors: boolean;
}): JSX.Element {
  const tier = tierColor(entry);
  const wordColor = tierColors ? (selected ? selectedRowTextColor(tier) : tier) : selected ? SELECTED_TEXT_COLOR : "white";
  const gray = selected ? selectedRowTextColor(AUXILIARY_TEXT_COLOR) : AUXILIARY_TEXT_COLOR;
  return <Text backgroundColor={selected ? SELECTED_ROW_COLOR : undefined}>
    <Text color={SELECTED_TEXT_COLOR} bold>{marker(selected)}</Text>
    <Text color={wordColor} bold={selected}>{cell(entry.vocabulary, columns.word)}</Text>
    <Text color={gray}>{cell(reading, columns.reading)}</Text>
    <Text color="white">{padLine(entry.meanings.find((meaning) => meaning.trim())?.trim() ?? "-", columns.meaning)}{"  "}</Text>
    <Text color={gray}>{padLine(TEST_TYPE_NAMES[type], columns.type)}</Text>
    <Text color="white">{padLine(comesBack(entry.nextTestDeadline), columns.nextTest)}</Text>
  </Text>;
}

/** The end of a test: how it went, with a score for each type if there were several, today's goal, and the words to look at again. */
export function PracticeResults({ practice, workbook, tagTypes, tts, playback, onAnotherTest, onClose, onQuit }: {
  practice: PracticeState; workbook: WorkbookRow; tagTypes: TagType[]; tts: TtsProvider; playback: TtsPlayback;
  onAnotherTest: () => void; onClose: () => void; onQuit: () => void;
}): JSX.Element {
  const { width, height } = useTerminalSize();
  const { missed, score, questions } = practice;
  const [{ todayPracticeCount, dailyGoal }] = useState(() => backend.getWorkbook(workbook.id) ?? workbook); // Counts this test.
  const [tierColors] = useState(() => backend.getTierColorsEnabled());
  const [selected, setSelected] = useState(0); // The row after the last missed word starts another test.
  const [opened, setOpened] = useState(false);
  const selectedEntry = missed.at(selected)?.entry;

  useInput((input, key) => {
    if (key.ctrl && input === "c") onQuit();
    else if (opened && selectedEntry) {
      if (key.escape || key.return) { playback.stop(); setOpened(false); }
      else if (!key.ctrl) playback.pressKey(workbook, selectedEntry, input);
    }
    else if (key.escape) onClose();
    else if (key.upArrow) setSelected(selected === 0 ? missed.length : selected - 1);
    else if (key.downArrow) setSelected(selected === missed.length ? 0 : selected + 1);
    else if (key.return) { if (selectedEntry) setOpened(true); else onAnotherTest(); }
  });

  const boxWidth = Math.max(1, Math.min(TEST_WIDTH, width - 4));
  const readings = useMemo(() => missed.map(({ entry }) => shownReading(entry.vocabulary, presetValue(workbook.metadataAttributes, entry, "kana"))), [missed, workbook]);
  if (opened && selectedEntry) return <PracticeDetails workbook={workbook} entry={selectedEntry} tagTypes={tagTypes} audioMessage={playback.message} hints={[...playHints(workbook, selectedEntry, tts), "Enter/Esc back"]} />;

  const scores = typeScores(questions, missed);
  const layout = resultsLayout(height, missed.length, scores.length);
  const columns = missedColumns(missed.map(({ entry }) => entry.vocabulary), readings, scores.length ? missed.map(({ type }) => TEST_TYPE_NAMES[type]) : [], boxWidth);
  const first = firstVisibleIndex(missed.length, Math.min(selected, missed.length - 1), layout.viewport);
  const { bar, color } = buildWorkbookProgress({ todayPracticeCount, dailyGoal }, SCORE_BAR_WIDTH);
  const blank = <BlankRows count={layout.gap} />;
  return <Box flexDirection="column">
    <BlankRows count={layout.topRows} />
    <PageTitle text={`Test finished - ${workbook.name}`} width={width} />
    {blank}
    <CenteredRow spans={[{ text: `${score} of ${questions.length}`, color: "white", bold: true }, { text: " right the first time" }]} width={width} />
    <PracticeStrip practice={practice} width={width} />
    {blank}
    <Box width={width} justifyContent="center"><Box width={boxWidth} flexDirection="column">
      {scores.map((score) => <Text key={score.type} wrap="truncate-end">{marker(false)}<TypeScoreText score={score} /></Text>)}
      {scores.length ? blank : null}
      <Text wrap="truncate-end">{marker(false)}{"Today".padEnd(SCORE_LABEL_WIDTH)}{dailyGoal === null ? countWords(todayPracticeCount) : <Text color={color}>{`${todayPracticeCount}/${dailyGoal}`.padEnd(SCORE_LABEL_WIDTH)}<ProgressText text={bar} color={color} />{todayPracticeCount >= dailyGoal ? "   goal met" : ""}</Text>}</Text>
      {blank}
      {missed.length ? <>
        <Text color={AUXILIARY_TEXT_COLOR}>{marker(false)}{padLine("Missed words", columns.word + columns.reading + columns.meaning + 2)}{padLine("Type", columns.type)}{padLine("Next test", columns.nextTest)}</Text>
        {missed.slice(first, first + layout.viewport).map((question, index) => <MissedRow key={question.entry.id} question={question} reading={readings[first + index]} columns={columns} selected={first + index === selected} tierColors={tierColors} />)}
        {missed.length > layout.viewport ? <Text color={AUXILIARY_TEXT_COLOR}>{marker(false)}{moreIndicator(first, layout.viewport, missed.length)}</Text> : null}
      </> : <Text color={AUXILIARY_TEXT_COLOR}>{marker(false)}No missed words.</Text>}
      <Text color={TABLE_LINE_COLOR}>{"─".repeat(boxWidth)}</Text>
      <Text color={selectedEntry ? ACCENT_COLOR : SELECTED_TEXT_COLOR} bold={!selectedEntry} backgroundColor={selectedEntry ? undefined : SELECTED_ROW_COLOR}>{padLine(`${marker(!selectedEntry)}+ Another test`, boxWidth)}</Text>
      {blank}
      <HintBar hints={[...(missed.length ? [["↑↓ choose", "↑↓"] as const] : []), selectedEntry ? "Enter open" : "Enter start", "Esc back"]} width={boxWidth} indent={3} />
    </Box></Box>
  </Box>;
}
