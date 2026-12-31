import { useMemo, useState } from "react";
import { Box, Text, useInput } from "ink";
import type { WorkbookRow } from "../../data/db.js";
import { TEST_TYPES, TEST_TYPE_DETAILS, TEST_TYPE_NAMES, TEST_TYPE_TASKS, type Question, type TestSettings } from "../../domain/questions.js";
import { EntryPageRow } from "../components/entry-details.js";
import { HintBar, type KeyHint } from "../components/hint-bar.js";
import { PageTitle } from "../components/page-title.js";
import { BlankRows, CenteredRow } from "../components/practice-question.js";
import { rowMarker, SettingRow } from "../components/setting-rows.js";
import { questionLayout, stepWords, TEST_LIST_WIDTH } from "../display/practice-display.js";
import { countWords, workbookDetail } from "../display/workbook-display.js";
import { backend } from "../services.js";
import { displayWidth, wrapSpans } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, TABLE_LINE_COLOR } from "../theme.js";
import { useTerminalSize } from "../use-terminal-size.js";

const ROWS = [...TEST_TYPES, "words", "start"] as const;
const MARKER_WIDTH = rowMarker(false).length;
const TASK_WIDTH = Math.max(...TEST_TYPES.map((type) => TEST_TYPE_TASKS[type].length));

type Columns = { name: number; value: number; words: number };
const WIDE_COLUMNS: Columns = { name: 14, value: 12, words: 15 };
const NARROW_COLUMNS: Columns = { name: 12, value: 10, words: 12 };

const TYPE_RULE = "Each word gets the type it missed, has not had yet, or had longest ago.";
const DETAILS = {
  words: "One question for each word. /test 30 starts with 30 words at once.",
  start: "These come from Settings, Test. Changes here are for this test only.",
};
const LONGEST_DETAIL = Math.max(...[TYPE_RULE, DETAILS.words, DETAILS.start].map(displayWidth));

/** What `/test` opens: the choices from Settings, to change for one test, and how many of its words get each type. */
export function PracticeStartScreen({ workbook, onStart, onCancel, onQuit }: {
  workbook: WorkbookRow; onStart: (settings: TestSettings, questions: Question[]) => void; onCancel: () => void; onQuit: () => void;
}): JSX.Element {
  const { width, height } = useTerminalSize();
  // The words stay the same while the settings change, and the test asks exactly these questions.
  const [order] = useState(() => backend.listPracticeOrder(workbook.id));
  const [{ due, rest }] = useState(() => workbookDetail(backend.listWorkbooks().find(({ id }) => id === workbook.id)!));
  const [settings, setSettings] = useState<TestSettings>({ ...workbook.testSettings, words: Math.min(workbook.testSettings.words, order.length) });
  const questions = useMemo(() => backend.listPracticeQuestions(workbook.id, order.slice(0, settings.words), settings.types), [workbook.id, order, settings]);
  const [selected, setSelected] = useState(ROWS.length - 1);
  const [notice, setNotice] = useState("");
  const row = ROWS[selected];

  function change(step: 1 | -1): void {
    setNotice("");
    if (row === "start") return;
    if (row === "words") return setSettings({ ...settings, words: stepWords(settings.words, step, order.length) });
    const types = TEST_TYPES.filter((type) => (type === row) !== settings.types.includes(type));
    if (types.length) setSettings({ ...settings, types });
    else setNotice("At least one type of question stays on.");
  }

  useInput((input, key) => {
    if (key.ctrl && input === "c") onQuit();
    else if (key.escape) onCancel();
    else if (key.return) onStart(settings, questions);
    else if (key.upArrow || key.downArrow) { setNotice(""); setSelected((selected + (key.upArrow ? ROWS.length - 1 : 1)) % ROWS.length); }
    else if (key.leftArrow) change(-1);
    else if (key.rightArrow || input === " ") change(1);
  });

  const boxWidth = Math.max(1, Math.min(TEST_LIST_WIDTH, width - 4));
  const hasTasks = (columns: Columns): boolean => MARKER_WIDTH + columns.name + columns.value + columns.words + TASK_WIDTH <= boxWidth;
  const columns = hasTasks(WIDE_COLUMNS) ? WIDE_COLUMNS : NARROW_COLUMNS;
  const { topRows, compact } = questionLayout(height, 1, 1);
  const blank = <BlankRows count={compact ? 0 : 1} />;
  const today = `today ${workbook.todayPracticeCount}${workbook.dailyGoal === null ? "" : `/${workbook.dailyGoal}`}`;
  const detail = row === "words" || row === "start" ? DETAILS[row] : hasTasks(columns) ? TYPE_RULE : TEST_TYPE_DETAILS[row];
  const detailWidth = Math.max(1, boxWidth - MARKER_WIDTH);
  const detailLines = wrapSpans([{ text: notice || detail, color: notice ? undefined : AUXILIARY_TEXT_COLOR }], detailWidth);
  const hints: KeyHint[] = [["↑↓ choose", "↑↓"], ...(row === "start" ? [] : [["←→ change", "←→"] as const]), "Enter start", "Esc back"];

  return <Box flexDirection="column">
    <BlankRows count={topRows} />
    <PageTitle text={`Test - ${workbook.name}`} width={width} />
    {blank}
    <CenteredRow spans={[{ text: due, color: "white" }, { text: `${due ? " · " : ""}${rest ? `${rest} · ` : ""}${today}`, color: AUXILIARY_TEXT_COLOR }]} width={width} />
    {blank}{blank}
    <Box width={width} justifyContent="center"><Box width={boxWidth} flexDirection="column">
      <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{rowMarker(false)}{"Test type".padEnd(columns.name + columns.value)}In this test</Text>
      {TEST_TYPES.map((type) => {
        const on = settings.types.includes(type), focused = row === type;
        const count = questions.filter((question) => question.type === type).length;
        return <SettingRow key={type} focused={focused} width={boxWidth} cells={[
          { text: rowMarker(focused) + TEST_TYPE_NAMES[type].padEnd(columns.name) },
          { text: `‹ ${on ? "On" : "Off"} ›`.padEnd(columns.value) },
          { text: (on || count ? countWords(count) : "").padEnd(columns.words), color: count ? undefined : AUXILIARY_TEXT_COLOR },
          // The meaning steps in for words that the other types cannot ask for.
          { text: !hasTasks(columns) ? "" : !on && count ? "only for words without a sentence" : TEST_TYPE_TASKS[type], color: AUXILIARY_TEXT_COLOR },
        ]} />;
      })}
      {blank}
      <SettingRow focused={row === "words"} width={boxWidth} cells={[{ text: rowMarker(row === "words") + "Words".padEnd(columns.name) }, { text: `‹ ${settings.words} ›` }]} />
      <Text color={TABLE_LINE_COLOR}>{"─".repeat(boxWidth)}</Text>
      <SettingRow focused={row === "start"} width={boxWidth} cells={[
        { text: `${rowMarker(row === "start")}Start`, color: ACCENT_COLOR },
        { text: `   ${countWords(questions.length)}, ${questions.length} ${questions.length === 1 ? "question" : "questions"}`, color: AUXILIARY_TEXT_COLOR },
      ]} />
      {blank}
      <Box marginLeft={MARKER_WIDTH} flexDirection="column">{Array.from({ length: LONGEST_DETAIL <= detailWidth ? 1 : 2 }, (_, index) => <EntryPageRow key={index} spans={detailLines[index] ?? []} />)}</Box>
      {blank}
      <HintBar hints={hints} width={boxWidth} indent={MARKER_WIDTH} />
    </Box></Box>
  </Box>;
}
