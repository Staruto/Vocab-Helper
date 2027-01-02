import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { Box, Text, useInput } from "ink";
import type { EntryRow, WorkbookRow } from "../../data/db.js";
import { correctReviewDays, REVIEW_SOON_DAYS, STARRED_REVIEW_DAYS } from "../../domain/calendar.js";
import { meaningChoices, type ListeningAnswer } from "../../domain/listening.js";
import type { Question, TestSettings } from "../../domain/questions.js";
import { starAdvice, type StarAdvice } from "../../domain/streak.js";
import { createOrchestrationController } from "../../state/ink-orchestration.js";
import { createInitialState, type Intent, type OrchestrationCapabilities, type PracticeState } from "../../state/orchestration.js";
import { practiceReviewSoon, practiceStar, practiceStreak, shownMeaning, startsWithoutMeaning } from "../../state/practice-session.js";
import type { TtsProvider } from "../../tts/tts.js";
import { HintBar, type KeyHint } from "../components/hint-bar.js";
import { PageTitle } from "../components/page-title.js";
import { PracticeDetails } from "../components/practice-details.js";
import { PracticeExit } from "../components/practice-exit.js";
import { BlankRows, PracticeQuestion } from "../components/practice-question.js";
import { PracticeResults } from "../components/practice-results.js";
import { ONLY_NEW_WORDS, questionLayout, TEST_WIDTH } from "../display/practice-display.js";
import { markHints, playHints } from "../entry-hints.js";
import { openPicture } from "../pictures/picture-viewer.js";
import { withPictures } from "../pictures/pictures.js";
import { backend, orchestrationCapabilities } from "../services.js";
import { ERROR_COLOR, SUCCESS_COLOR } from "../theme.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { useTtsPlayback } from "../use-tts-playback.js";

const STAR_ADVICE = { consider: "If it felt easy, star it with Ctrl+T.", recommend: "You know this word well. Star it with Ctrl+T." };

/** What a streak means for the word, or an empty text while it is too short. */
function streakMessage(streak: number, advice: StarAdvice | null, longerWaits: boolean): string {
  if (!advice) return "";
  if (!longerWaits) return `${streak} in a row. ${STAR_ADVICE[advice]}`;
  const nextTest = `Next test in ${correctReviewDays({ starred: false, correctStreak: streak, longerWaits })} days`;
  // A well-known word already waits as long as a starred one.
  return advice === "recommend" ? `${streak} in a row. You know this word well. ${nextTest}.`
    : `${streak} in a row. ${nextTest}. If it felt easy, star it for ${STARRED_REVIEW_DAYS}.`;
}

/** What the last answer or mark means for the word. */
function wordMessage(practice: PracticeState, longerWaits: boolean): string {
  const starred = practiceStar(practice);
  if (practiceReviewSoon(practice)) return `△ Marked. Next test in ${REVIEW_SOON_DAYS} days, before other reviews.`;
  if (starred) return `★ Starred. Next test in ${STARRED_REVIEW_DAYS} days. A mistake removes the star.`;
  if (starred === false && practice.current?.entry.starred) return "Star removed.";
  const streak = practiceStreak(practice);
  return streakMessage(streak, starred === false ? starAdvice(streak) : null, longerWaits);
}

/** What Tab does before the answer. A question that starts without a meaning can also hide it again. */
function meaningHints(practice: PracticeState, meaningCount: number): KeyHint[] {
  const meaning = shownMeaning(practice);
  if (meaning === null) return ["Tab show meaning"];
  if (startsWithoutMeaning(practice) && meaning === meaningCount - 1) return ["Tab hide meaning"];
  return meaningCount > 1 ? ["Tab cycle meanings"] : [];
}

/** The keys that work right now. This is the only place the page lists them. */
function buildKeyHints(practice: PracticeState, choiceCount: number, workbook: WorkbookRow, tts: TtsProvider): KeyHint[] {
  const { phase, current, feedback, answerShown } = practice;
  if (phase === "saveFailed") return ["Enter retry saving", "Esc discard results"];
  if (phase === "empty" || !current) return ["Enter/Esc back"];
  if (!feedback && current.type === "listening") return [
    ...(practice.heard ? [[`0-${choiceCount} or ↑↓ Enter choose`, `0-${choiceCount} choose`] as const] : []), ["P play again", "P play"], ["Tab can't listen", "Tab skip"], "Esc leave",
  ];
  const pictureHints: KeyHint[] = current.picture ? [["Ctrl+O open picture", "Ctrl+O picture"]] : [];
  if (!feedback) return [...meaningHints(practice, workbook.meaningAttributes.length), ...pictureHints, "Enter submit", "Esc leave"];
  if (!answerShown) return ["Tab/Backspace retry", "Enter show answer", "Esc leave"];
  return [
    ...pictureHints,
    ...playHints(workbook, current.entry, tts),
    ...markHints({ starred: practiceStar(practice), reviewSoon: practiceReviewSoon(practice) }),
    ...(phase === "detail" ? ["Enter continue", "Esc back"] : [["Tab view details", "Tab details"] as const, "Enter continue", "Esc leave"]),
  ];
}

/** A test, from its first question to its results. Another test after it has the same settings. */
export function PracticeScreen({ workbook, settings, questions, tts, capabilities = orchestrationCapabilities, onCancel, onQuit }: {
  workbook: WorkbookRow; settings: TestSettings; /** The questions of the first test, if they are already chosen. */ questions?: Question[];
  tts: TtsProvider; /** Where the test gets its words and saves its results. */ capabilities?: OrchestrationCapabilities; onCancel: () => void; onQuit: () => void;
}): JSX.Element {
  const { width, height } = useTerminalSize();
  const [savedWords] = useState(() => backend.listSavedWords(workbook.id));
  const [initialState] = useState(() => createInitialState(workbook, [], orchestrationCapabilities.reads.listTagTypes(workbook.id)));
  const [orchestration, setOrchestration] = useState(initialState);
  /** The way out of an unfinished test that was asked for, until it is confirmed. */
  const [exit, setExit] = useState<"leave" | "quit" | null>(null);
  const controller = useRef<ReturnType<typeof createOrchestrationController> | null>(null);
  const { practice, tagTypes } = orchestration;
  const { current } = practice;
  const playback = useTtsPlayback(tts);
  useLayoutEffect(() => {
    const nextController = createOrchestrationController(initialState, capabilities, setOrchestration);
    controller.current = nextController;
    if (questions) dispatch({ type: "practiceStarted", questions: withPictures(workbook, questions) });
    else startTest();
    return () => { nextController.dispose(); };
  }, []);
  const choices = useMemo(() => current?.type === "listening" ? meaningChoices(current.entry, workbook.metadataAttributes, savedWords, practice.retryNumber) : [], [current, practice.retryNumber]);
  const isListening = choices.length > 0 && practice.feedback === null;
  useEffect(() => { if (isListening) listen(current!.entry); }, [isListening, choices]);

  const starred = practiceStar(practice);
  const streak = practiceStreak(practice);
  // The details show the streak and star of this session, so its advice matches the message below it. The old deadline no longer counts.
  const shownEntry = useMemo(() => practice.phase === "detail" && current
    ? { ...current.entry, nextTestDeadline: null, correctStreak: streak, starred: starred !== null && current.entry.tier === "green" ? starred : current.entry.starred } : null, [practice.phase, current, streak, starred]);

  function dispatch(intent: Intent): void {
    void controller.current?.dispatch(intent);
  }

  function startTest(): void {
    dispatch({ type: "practiceQuestionsRequested", workbookId: workbook.id, settings });
  }

  /** Plays the word of a Listening question. Its meanings appear after the sound. Without a sound, or without other meanings, the question asks for the word instead. */
  function listen(entry: EntryRow): void {
    const end = (played: boolean): void => {
      if (played) dispatch({ type: "practiceWordHeard" });
      else if (!controller.current?.getState().practice.heard) dispatch({ type: "practiceListeningSkipped" });
    };
    if (choices.length < 2 || !playback.pressKey(workbook, entry, "p", end)) end(false);
  }

  function leave(callback: () => void): void {
    playback.stop();
    dispatch({ type: "practiceCancelled" });
    controller.current?.dispose();
    callback();
  }

  useInput((input, key) => {
    const latest = controller.current?.getState();
    if (!latest || latest.practice.phase === "saving") return;
    const { phase, feedback, answerShown, current } = latest.practice;
    const isUnfinished = current !== null || phase === "saveFailed";
    if (key.ctrl && input === "c") return isUnfinished ? setExit("quit") : leave(onQuit);
    if (key.ctrl && input === "t") return dispatch({ type: "practiceStarToggled" });
    if (key.ctrl && input === "r") return dispatch({ type: "practiceReviewSoonToggled" });
    if (key.ctrl && input === "o") { if (current?.picture) void openPicture(current.picture.file); return; }
    if (phase === "detail" && key.escape) return dispatch({ type: "practiceDetailClosed" });
    if (key.escape) return isUnfinished ? setExit("leave") : leave(onCancel);
    if (phase === "saveFailed") { if (key.return) dispatch({ type: "practiceSaveRetried" }); return; }
    if (phase === "empty") { if (key.return) leave(onCancel); return; }
    if (!current) return;
    if (answerShown) {
      if (key.return) {
        playback.stop(); // The next question can be the same word.
        dispatch({ type: "practiceContinued" });
      }
      else if (key.tab && !key.shift) dispatch({ type: "practiceDetailRequested" });
      else if (!key.ctrl) playback.pressKey(workbook, current.entry, input);
    } else if (feedback) {
      if (key.return) dispatch({ type: "practiceAnswerRevealed" });
      else if (key.backspace || key.delete || (key.tab && !key.shift)) dispatch({ type: "practiceAnswerRetried" });
    } else if (current.type === "listening") {
      const { heard, chosen } = latest.practice;
      const typed = input.normalize("NFKC").toLowerCase(); // A Japanese input method can type full-width numbers.
      const answers: ListeningAnswer[] = [...choices.map(({ entryId }) => entryId), "unknown"];
      const selected = answers.findIndex((answer) => answer === chosen);
      if (key.tab && !key.shift) {
        playback.stop();
        dispatch({ type: "practiceListeningSkipped" });
      }
      else if (typed === "p") listen(current.entry);
      else if (!heard) return;
      else if (key.downArrow) dispatch({ type: "practiceMeaningSelected", answer: answers[(selected + 1) % answers.length] });
      else if (key.upArrow) dispatch({ type: "practiceMeaningSelected", answer: answers.at(Math.max(selected, 0) - 1)! });
      else if (key.return && chosen) dispatch({ type: "practiceMeaningChosen", answer: chosen });
      else if (/^\d$/.test(typed) && Number(typed) <= choices.length) dispatch({ type: "practiceMeaningChosen", answer: answers.at(Number(typed) - 1)! }); // 0 is the last one.
    } else if (key.return) {
      playback.stop(); // Clears the message about a word that could not be played.
      dispatch({ type: "practiceAnswerSubmitted", answer: latest.commandBuffer });
    }
    else if (key.tab && !key.shift) dispatch({ type: "practiceMeaningCycled" });
  }, { isActive: practice.phase !== "done" && !exit }); // The results and the question about leaving have their own keys.

  if (practice.phase === "done") return <PracticeResults practice={practice} workbook={workbook} tagTypes={tagTypes} tts={tts} playback={playback} onAnotherTest={startTest} onClose={() => leave(onCancel)} onQuit={() => leave(onQuit)} />;
  if (exit) return <PracticeExit practice={practice} workbook={workbook} quits={exit === "quit"} onContinue={() => setExit(null)} onLeave={() => leave(exit === "quit" ? onQuit : onCancel)} onQuit={() => leave(onQuit)} />;
  const hints = buildKeyHints(practice, choices.length, workbook, tts);
  // Before the answer, only Listening plays something.
  const soundMessage = playback.message && current?.type === "meaning" && !practice.feedback ? `No sound: ${playback.message.replace(/\.?$/, ".")} This word is asked by its meaning instead.` : playback.message;
  const message = wordMessage(practice, workbook.longerWaits);
  if (shownEntry) return <PracticeDetails workbook={workbook} entry={shownEntry} tagTypes={tagTypes} message={message} audioMessage={playback.message} hints={hints} />;
  if (current) return <PracticeQuestion practice={practice} question={current} choices={choices} workbook={workbook} tagTypes={tagTypes} answer={orchestration.commandBuffer} onAnswerChange={(answer) => dispatch({ type: "practiceAnswerChanged", answer })}
    message={soundMessage ? { text: soundMessage, color: ERROR_COLOR } : { text: message, color: SUCCESS_COLOR }} hints={hints} />;
  const boxWidth = Math.max(1, Math.min(TEST_WIDTH, width - 4));
  return <Box flexDirection="column">
    <BlankRows count={questionLayout(height, 1, 1).topRows} />
    <PageTitle text={`Test - ${workbook.name}`} width={width} />
    {orchestration === initialState ? null : <Box width={width} justifyContent="center"><Box width={boxWidth} flexDirection="column">
      <Text> </Text>
      <Text color={practice.error ? ERROR_COLOR : undefined}>{practice.error ?? (workbook.wordCount ? ONLY_NEW_WORDS : `No entries available in ${workbook.name}.`)}</Text>
      <Text> </Text>
      <HintBar hints={hints} width={boxWidth} />
    </Box></Box>}
  </Box>;
}
