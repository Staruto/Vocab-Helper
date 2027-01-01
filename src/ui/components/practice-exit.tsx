import { useState } from "react";
import { Box, Text, useInput } from "ink";
import type { WorkbookRow } from "../../data/db.js";
import type { PracticeState } from "../../state/orchestration.js";
import { CHOICE_ROWS, questionLayout } from "../display/practice-display.js";
import { countWords } from "../display/workbook-display.js";
import { ACCENT_COLOR, SELECTED_TEXT_COLOR } from "../theme.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { ChoiceRow } from "./choice-row.js";
import { HintBar } from "./hint-bar.js";
import { PageTitle } from "./page-title.js";
import { BlankRows, CenteredRow, PracticeStrip, questionBox } from "./practice-question.js";

/** Asks before an unfinished test is left, because its answers are only saved at the end. It takes the place of the question, so the rows above stay where they are. */
export function PracticeExit({ practice, workbook, quits, onContinue, onLeave, onQuit }: {
  practice: PracticeState; workbook: WorkbookRow; /** Leaving the test also quits the app. */ quits: boolean;
  onContinue: () => void; onLeave: () => void; onQuit: () => void;
}): JSX.Element {
  const { width, height } = useTerminalSize();
  const [leaves, setLeaves] = useState(false); // Enter is the key for answers, so it must not leave by accident.

  useInput((input, key) => {
    if (key.ctrl && input === "c") onQuit();
    else if (key.escape) onContinue();
    else if (key.upArrow || key.downArrow) setLeaves(!leaves);
    else if (key.return) { if (leaves) onLeave(); else onContinue(); }
  });

  const { boxWidth, left, hintRows } = questionBox(width);
  const { topRows, compact, gaps, promptRows } = questionLayout(height, 1, hintRows, practice.current?.type === "listening" ? CHOICE_ROWS : 1);
  const answered = practice.results.length;
  const verb = quits ? "Quit" : "Leave";
  const rule = <Text color={ACCENT_COLOR}>{" ".repeat(left)}{"─".repeat(boxWidth)}</Text>;
  return <Box flexDirection="column">
    <BlankRows count={topRows} />
    <PageTitle text={`Test - ${workbook.name}`} width={width} />
    <BlankRows count={gaps.title} />
    <PracticeStrip practice={practice} width={width} />
    <BlankRows count={compact ? 0 : 1 + gaps.progress} />
    <CenteredRow spans={[{ text: quits ? "Quit the app?" : "Leave this test?", color: SELECTED_TEXT_COLOR, bold: true }]} width={width} />
    <BlankRows count={gaps.kind} />
    <CenteredRow spans={[{ text: answered ? `Your answers for ${countWords(answered)} won't be saved.` : "No answers yet, so nothing is lost.", color: "white" }]} width={width} />
    <BlankRows count={promptRows - 1 + gaps.beforeAnswer} />
    {rule}
    <Box marginLeft={left} flexDirection="column">
      <ChoiceRow text="Continue the test" selected={!leaves} width={boxWidth} color="white" />
      <ChoiceRow text={`${verb} ${answered ? "without saving" : "now"}`} selected={leaves} width={boxWidth} color="white" />
    </Box>
    {rule}
    <BlankRows count={gaps.afterAnswer} />
    <HintBar hints={[["↑↓ choose", "↑↓"], "Enter confirm", ["Esc continue the test", "Esc continue"]]} width={width} indent={left} />
  </Box>;
}
