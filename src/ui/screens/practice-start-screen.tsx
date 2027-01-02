import { useMemo, useState } from "react";
import { Box, Text, useInput } from "ink";
import type { WorkbookRow } from "../../data/db.js";
import { newWordsLeft, stepMode, TEST_MODE_DETAILS, TEST_MODE_NAMES, TEST_TYPES, TEST_TYPE_DETAILS, TEST_TYPE_NAMES, TEST_TYPE_TASKS, wordsForMode, workbookTestTypes, type Question, type TestMode, type TestSettings, type TestType } from "../../domain/questions.js";
import type { TtsProvider } from "../../tts/tts.js";
import { EntryPageRow } from "../components/entry-details.js";
import { HintBar, type KeyHint } from "../components/hint-bar.js";
import { PageTitle } from "../components/page-title.js";
import { BlankRows, CenteredRow } from "../components/practice-question.js";
import { rowMarker, SettingRow } from "../components/setting-rows.js";
import { ONLY_NEW_WORDS, questionLayout, stepWords } from "../display/practice-display.js";
import { countWords, workbookDetail } from "../display/workbook-display.js";
import { backend } from "../services.js";
import { displayWidth, wrapSpans } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, TABLE_LINE_COLOR } from "../theme.js";
import { useTerminalSize } from "../use-terminal-size.js";

const BOX_WIDTH = 92;
/** Up to this height, one blank row fewer leaves room for a detail of two lines. */
const TIGHT_HEIGHT = 20;
const MARKER_WIDTH = rowMarker(false).length;
const TASK_WIDTH = Math.max(...TEST_TYPES.map((type) => TEST_TYPE_TASKS[type].length));

type Columns = { name: number; value: number; words: number };
const WIDE_COLUMNS: Columns = { name: 14, value: 12, words: 15 };
const NARROW_COLUMNS: Columns = { name: 12, value: 10, words: 12 };

const TYPE_RULE = "Each word gets new types first, then missed ones, then its oldest one.";
const NEW_BY_MEANING = "New words start with Meaning, also when it is off.";
const NO_NEW_WORDS = "No new words are left, so every mode asks the same words.";
const DETAILS = {
  words: "One question for each word. /test 30 starts with 30 words at once.",
  start: "These come from Settings, Test. Changes here are for this test only.",
};
const LONGEST_DETAIL = Math.max(...[...Object.values(TEST_MODE_DETAILS), TYPE_RULE, NEW_BY_MEANING, NO_NEW_WORDS, ONLY_NEW_WORDS, DETAILS.words, DETAILS.start].map(displayWidth));

/** Why Listening cannot be used right now, or undefined when it can. */
function listeningProblem(tts: TtsProvider): string | undefined {
  const hasVoice = tts.supports("JP") && !tts.configurationErrorForLanguage?.("JP");
  return hasVoice ? tts.playbackUnavailable : "Listening needs a voice. Set one up in Settings, Text-to-speech.";
}

/** The types from Settings that a test can use right now. Without a voice, Listening is left out. */
export function askableTypes(workbook: WorkbookRow, tts: TtsProvider): TestType[] {
  const askable = workbookTestTypes(workbook).filter((type) => workbook.testSettings.types.includes(type) && (type !== "listening" || !listeningProblem(tts)));
  return askable.length ? askable : ["meaning"];
}

function newWordsText(count: number): string { return `${count} new ${count === 1 ? "word" : "words"}`; }

/** What a mode asks, in a few words. Without a daily goal, Auto is the same as Learn. */
function modeTask(mode: TestMode, dailyGoal: number | null): string {
  if (mode === "review") return "reviews only, no new words";
  return mode === "learn" || dailyGoal === null ? "new words first, then reviews" : `${newWordsText(dailyGoal)} a day, then reviews`;
}

/** What a mode asks, in full. For Auto, this is how far today's new words are. */
function modeDetail(mode: TestMode, dailyGoal: number | null, learnedToday: number): string {
  if (mode !== "auto") return TEST_MODE_DETAILS[mode];
  if (dailyGoal === null) return "Without a daily goal, Auto asks new words first, like Learn.";
  return newWordsLeft(dailyGoal, learnedToday) ? `Up to ${newWordsText(dailyGoal)} a day, ${learnedToday} so far today. Reviews fill up the rest.`
    : `Today's ${newWordsText(dailyGoal)} ${dailyGoal === 1 ? "is" : "are"} done, so Auto asks only reviews.`;
}

/** Which words Meaning asks for while it is off: new ones, and those that the other types cannot ask for. */
function meaningStepsIn(newWords: number, words: number): string {
  return !newWords ? "only for words without a sentence" : newWords === words ? "only for new words" : "new words and ones without a sentence";
}

/** What `/test` opens: the choices from Settings, to change for one test, and how many of its words get each type. */
export function PracticeStartScreen({ workbook, tts, onStart, onCancel, onQuit }: {
  workbook: WorkbookRow; tts: TtsProvider; onStart: (settings: TestSettings, questions: Question[]) => void; onCancel: () => void; onQuit: () => void;
}): JSX.Element {
  const { width, height } = useTerminalSize();
  // The words and their draws stay the same while the settings change, and the test asks exactly these questions.
  const [order] = useState(() => backend.listPracticeOrder(workbook.id));
  const [learnedToday] = useState(() => backend.countLearnedToday(workbook.id));
  const [{ due, rest }] = useState(() => workbookDetail(backend.listWorkbooks().find(({ id }) => id === workbook.id)!));
  const [settings, setSettings] = useState<TestSettings>({ ...workbook.testSettings, types: askableTypes(workbook, tts) });
  const words = wordsForMode(order, settings.mode, newWordsLeft(workbook.dailyGoal, learnedToday));
  const available = words.length;
  const questions = useMemo(() => backend.listPracticeQuestions(workbook.id, words.slice(0, settings.words), settings.types), [workbook.id, order, settings]);
  const newWords = questions.filter(({ entry }) => entry.lastTested === null).length;
  const types = workbookTestTypes(workbook);
  const rows = ["mode", ...types, "words", "start"] as const;
  const [selected, setSelected] = useState(rows.length - 1);
  const [notice, setNotice] = useState("");
  const row = rows[selected];
  const problem = listeningProblem(tts);

  function change(step: 1 | -1): void {
    setNotice("");
    if (row === "start" || (row === "listening" && problem) || (row === "words" && !available)) return;
    if (row === "mode") return setSettings({ ...settings, mode: stepMode(settings.mode, step) });
    if (row === "words") return setSettings({ ...settings, words: stepWords(questions.length, step, available) });
    const next = types.filter((type) => (type === row) !== settings.types.includes(type));
    if (next.length) setSettings({ ...settings, types: next });
    else setNotice("At least one type of question stays on.");
  }

  useInput((input, key) => {
    if (key.ctrl && input === "c") onQuit();
    else if (key.escape) onCancel();
    else if (key.return) { if (available) onStart(settings, questions); }
    else if (key.upArrow || key.downArrow) { setNotice(""); setSelected((selected + (key.upArrow ? rows.length - 1 : 1)) % rows.length); }
    else if (key.leftArrow) change(-1);
    else if (key.rightArrow || input === " ") change(1);
  });

  const boxWidth = Math.max(1, Math.min(BOX_WIDTH, width - 4));
  const hasTasks = (columns: Columns): boolean => MARKER_WIDTH + columns.name + columns.value + columns.words + TASK_WIDTH <= boxWidth;
  const columns = hasTasks(WIDE_COLUMNS) ? WIDE_COLUMNS : NARROW_COLUMNS;
  const { topRows, compact } = questionLayout(height, 1, 1);
  const blank = <BlankRows count={compact ? 0 : 1} />;
  const today = `today ${workbook.todayPracticeCount}${workbook.dailyGoal === null ? "" : `/${workbook.dailyGoal}`}`;
  const detail = row === "listening" && problem ? problem : !available ? ONLY_NEW_WORDS : row === "words" || row === "start" ? DETAILS[row]
    : row === "mode" ? order.some(({ isNew }) => isNew) ? modeDetail(settings.mode, workbook.dailyGoal, learnedToday) : NO_NEW_WORDS
    : !hasTasks(columns) ? TEST_TYPE_DETAILS[row] : newWords && !settings.types.includes("meaning") ? NEW_BY_MEANING : TYPE_RULE;
  const detailWidth = Math.max(1, boxWidth - MARKER_WIDTH);
  const detailLines = wrapSpans([{ text: notice || detail, color: notice ? undefined : AUXILIARY_TEXT_COLOR }], detailWidth);
  const hints: KeyHint[] = [["↑↓ choose", "↑↓"], ...(row === "start" ? [] : [["←→ change", "←→"] as const]), ...(available ? ["Enter start"] : []), "Esc back"];

  return <Box flexDirection="column">
    <BlankRows count={topRows} />
    <PageTitle text={`Test - ${workbook.name}`} width={width} />
    {blank}
    <CenteredRow spans={[{ text: due, color: "white" }, { text: `${due ? " · " : ""}${rest ? `${rest} · ` : ""}${today}`, color: AUXILIARY_TEXT_COLOR }]} width={width} />
    {blank}{height > TIGHT_HEIGHT ? blank : null}
    <Box width={width} justifyContent="center"><Box width={boxWidth} flexDirection="column">
      <SettingRow focused={row === "mode"} width={boxWidth} cells={[
        { text: rowMarker(row === "mode") + "Mode".padEnd(columns.name) },
        { text: `‹ ${TEST_MODE_NAMES[settings.mode]} ›`.padEnd(columns.value) },
        { text: (settings.mode === "review" ? "" : `${newWords} new`).padEnd(columns.words), color: newWords ? undefined : AUXILIARY_TEXT_COLOR },
        { text: hasTasks(columns) ? modeTask(settings.mode, workbook.dailyGoal) : "", color: AUXILIARY_TEXT_COLOR },
      ]} />
      {blank}
      <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{rowMarker(false)}{"Test type".padEnd(columns.name + columns.value)}In this test</Text>
      {types.map((type) => {
        const on = settings.types.includes(type), focused = row === type;
        const count = questions.filter((question) => question.type === type).length;
        return <SettingRow key={type} focused={focused} width={boxWidth} cells={[
          { text: rowMarker(focused) + TEST_TYPE_NAMES[type].padEnd(columns.name) },
          { text: `‹ ${on ? "On" : "Off"} ›`.padEnd(columns.value) },
          { text: (on || count ? countWords(count) : "").padEnd(columns.words), color: count ? undefined : AUXILIARY_TEXT_COLOR },
          { text: !hasTasks(columns) ? "" : !on && count ? meaningStepsIn(newWords, count) : type === "listening" && problem ? "needs a voice" : TEST_TYPE_TASKS[type], color: AUXILIARY_TEXT_COLOR },
        ]} />;
      })}
      {blank}
      <SettingRow focused={row === "words"} width={boxWidth} cells={[{ text: rowMarker(row === "words") + "Words".padEnd(columns.name) }, { text: `‹ ${questions.length} ›` }]} />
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
