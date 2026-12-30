import React, { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { Box, Text, useInput } from "ink";
import { WorkbookRow } from "../../data/db.js";
import { fitTagBadges, visibleAssignedTagGroups } from "../../domain/tag-display.js";
import { CaretInputLine } from "../components/text-input.js";
import { createInitialState, type PracticeState } from "../../state/orchestration.js";
import { practiceReviewSoon, practiceStar, practiceStreak } from "../../state/practice-session.js";
import { correctReviewDays, REVIEW_SOON_DAYS, STARRED_REVIEW_DAYS } from "../../domain/calendar.js";
import { starAdvice, type StarAdvice } from "../../domain/streak.js";
import { createOrchestrationController } from "../../state/ink-orchestration.js";
import { type TtsProvider } from "../../tts/tts.js";
import { ttsTargetForKey } from "../../tts/tts-target.js";
import { truncate, displayWidth, padLine } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, ERROR_COLOR, SUCCESS_COLOR, TAG_BADGE_COLOR } from "../theme.js";
import { orchestrationCapabilities } from "../services.js";
import { useTtsPlayback } from "../use-tts-playback.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { usableRows } from "../viewport.js";
import { EntryDetails } from "../components/entry-details.js";
import { useEntryPage } from "../use-entry-page.js";
import { HintBar, type KeyHint } from "../components/hint-bar.js";
import { PageTitle } from "../components/page-title.js";
import { markHints, playHints } from "../entry-hints.js";

const QUESTION_FIXED_ROWS = 9;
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

/** The keys that work right now. This is the only place the page lists them. */
function buildKeyHints(practice: PracticeState, workbook: WorkbookRow, tts: TtsProvider): KeyHint[] {
  const marks = markHints({ starred: practiceStar(practice), reviewSoon: practiceReviewSoon(practice) });
  switch (practice.phase) {
    case "loading": return ["Esc cancel"];
    case "saving": return [];
    case "saveFailed": return ["Enter retry saving", "Esc discard results"];
    case "empty": case "done": return ["Enter/Esc back"];
    case "detail": return [...(practice.currentEntry ? playHints(workbook, practice.currentEntry, tts) : []), ...marks, "Enter/Esc back"];
  }
  if (practice.feedback === "Incorrect!") return ["Tab/Backspace retry", "Enter view details", "Esc cancel"];
  if (practice.feedback === "Correct!") return [...marks, ["Tab view details", "Tab details"], "Enter continue", "Esc cancel"];
  return ["Tab cycle meanings", "Enter submit", "Esc cancel"];
}

function PracticeTagLine({ typeName, tagNames, width }: { typeName: string; tagNames: string[]; width: number }): JSX.Element | null {
  const label = truncate(`${typeName}:`, Math.max(1, Math.floor(width * 0.4)));
  const badges = fitTagBadges(tagNames, Math.max(0, width - displayWidth(label) - 1), displayWidth);
  if (badges.length === 0) return null;
  return <Text><Text color={AUXILIARY_TEXT_COLOR}>{label} </Text>{badges.map((badge, index) => <React.Fragment key={`${index}-${badge}`}>{index > 0 ? " " : ""}<Text color={TAG_BADGE_COLOR}>{badge}</Text></React.Fragment>)}</Text>;
}

export function PracticeScreen({ workbook, count, tts, onCancel, onQuit, onDone }: { workbook: WorkbookRow; count: number; tts: TtsProvider; onCancel: () => void; onQuit: () => void; onDone: (score: number, total: number) => void }): JSX.Element {
  const { width, height } = useTerminalSize();
  const [orchestration, setOrchestration] = useState(() => createInitialState(workbook, [], orchestrationCapabilities.reads.listTagTypes(workbook.id)));
  const controller = useRef<ReturnType<typeof createOrchestrationController> | null>(null);
  const practice = orchestration.practice;
  const tagTypes = orchestration.tagTypes;
  const current = practice.currentEntry;
  const { message: audioMessage, stop: stopAudio, play: playAudio } = useTtsPlayback(tts);
  useEffect(() => { stopAudio(); }, [practice.phase, current?.id, tts]);
  useLayoutEffect(() => {
    const nextController = createOrchestrationController(
      createInitialState(workbook, [], orchestrationCapabilities.reads.listTagTypes(workbook.id)),
      orchestrationCapabilities, setOrchestration,
    );
    controller.current = nextController;
    void nextController.dispatch({ type: "practiceCandidatesRequested", workbookId: workbook.id, count });
    return () => { nextController.dispose(); };
  }, [workbook.id, count]);

  const starred = practiceStar(practice);
  const streak = practiceStreak(practice);
  // The review shows the streak and star of this session, so its advice matches the message below it. The old deadline no longer counts.
  const shownEntry = useMemo(() => practice.phase === "detail" && current
    ? { ...current, nextTestDeadline: null, correctStreak: streak, starred: starred !== null && current.tier === "green" ? starred : current.starred } : null, [practice.phase, current, streak, starred]);
  const page = useEntryPage(workbook, shownEntry, tagTypes, width);

  function dispatch(intent: import("../../state/orchestration.js").Intent): void {
    void controller.current?.dispatch(intent);
  }

  function leave(callback: () => void): void {
    stopAudio();
    dispatch({ type: "practiceCancelled" });
    controller.current?.dispose();
    callback();
  }

  useInput((input, key) => {
    const latest = controller.current?.getState();
    if (latest?.practice.phase === "saving") return;
    if (key.ctrl && input === "c") return leave(onQuit);
    if (key.ctrl && input === "t") { dispatch({ type: "practiceStarToggled" }); return; }
    if (key.ctrl && input === "r") { dispatch({ type: "practiceReviewSoonToggled" }); return; }
    if (latest?.practice.phase === "detail") {
      if (!key.ctrl && input.toLowerCase() === "s") { stopAudio(); return; }
      if (!key.ctrl && latest.practice.currentEntry && workbook.vocabularyLanguageCode && tts.supports(workbook.vocabularyLanguageCode)) {
        const target = ttsTargetForKey(workbook, latest.practice.currentEntry, input);
        if (target) { playAudio(workbook.vocabularyLanguageCode, target.text); return; }
      }
      if (key.return || key.escape) { stopAudio(); dispatch({ type: "practiceDetailContinued" }); }
      return;
    }
    if (key.escape) return leave(onCancel);
    if (!latest) return;
    const p = latest.practice;
    if (p.phase === "loading") return;
    if (p.phase === "saveFailed") { if (key.return) dispatch({ type: "practiceSaveRetried" }); return; }
    if (p.phase === "empty") { if (key.return) leave(onCancel); return; }
    if (p.phase === "done") { if (key.return) leave(() => onDone(p.score, p.candidates.length)); return; }
    if (p.feedback !== null) {
      if (key.return) dispatch({ type: p.feedback === "Incorrect!" ? "practiceDetailRequested" : "practiceRetryAdvanced" });
      else if (p.feedback === "Incorrect!" && (key.backspace || key.delete)) dispatch({ type: "practiceAnswerRetried" });
      else if (key.tab && !key.shift) dispatch({ type: p.feedback === "Incorrect!" ? "practiceAnswerRetried" : "practiceDetailRequested" });
      return;
    }
    if (key.tab) { if (!key.shift) dispatch({ type: "practiceMeaningCycled" }); return; }
    if (key.return) dispatch({ type: "practiceAnswerSubmitted", answer: latest.commandBuffer });
  });

  const hintBar = <HintBar hints={buildKeyHints(practice, workbook, tts)} width={width} />;
  if (practice.phase === "saveFailed") return <Box flexDirection="column"><Text color={ERROR_COLOR}>{practice.error}</Text>{hintBar}</Box>;
  if (practice.phase === "empty") return <Box flexDirection="column"><Text>{practice.error ?? `No entries available in ${workbook.name}.`}</Text>{hintBar}</Box>;
  if (practice.phase === "done") return <Box flexDirection="column"><PageTitle text={`Practice - ${workbook.name}`} width={width} /><Text>{padLine("", width)}</Text><Text color={SUCCESS_COLOR}>{padLine(`Final initial-round score: ${practice.score}/${practice.candidates.length}`, width)}</Text><Text>{padLine("", width)}</Text>{hintBar}</Box>;
  const starMessage = starred ? `★ Starred. Next test in ${STARRED_REVIEW_DAYS} days. A mistake removes the star.` : starred === false && current?.starred ? "Star removed." : "";
  const reviewSoon = practiceReviewSoon(practice);
  const markMessage = reviewSoon ? `△ Marked. Next test in ${REVIEW_SOON_DAYS} days, before other words.` : starMessage;
  const advice = starred === false ? starAdvice(streak) : null;
  const statusMessage = markMessage || streakMessage(streak, advice, workbook.longerWaits);
  if (shownEntry && page) return <Box flexDirection="column">
    <EntryDetails title={{ vocabulary: shownEntry.vocabulary }} page={page} width={width} maxRows={usableRows(height) - 1 - (statusMessage ? 1 : 0) - (audioMessage ? 1 : 0)} />
    {statusMessage ? <Text color={SUCCESS_COLOR}>{padLine(statusMessage, width)}</Text> : null}
    {audioMessage ? <Text color={ERROR_COLOR}>{padLine(audioMessage, width)}</Text> : null}
    {hintBar}
  </Box>;
  const roundLabel = practice.phase === "retry" ? `Retry round ${practice.retryNumber} - Question ${practice.index + 1}/${practice.retryRound.length}` : `Question ${practice.index + 1}/${practice.candidates.length}`;
  const visibleTagGroups = current ? visibleAssignedTagGroups(current, tagTypes).slice(0, Math.max(0, usableRows(height) - QUESTION_FIXED_ROWS)) : [];
  return <Box flexDirection="column"><PageTitle text={`Practice - ${workbook.name}`} width={width} /><Text color={AUXILIARY_TEXT_COLOR}>{padLine(roundLabel, width)}</Text><Text>{padLine("", width)}</Text><Text>{padLine(`${workbook.meaningAttributes[practice.meaningIndex]?.label ?? "Primary Meaning"}: ${current?.meanings[practice.meaningIndex] || "-"}`, width)}</Text>{visibleTagGroups.map((group) => <PracticeTagLine key={group.typeId} typeName={group.typeName} tagNames={group.tagNames} width={width} />)}<Text>{padLine("", width)}</Text><CaretInputLine key={`${practice.phase}-${practice.index}-${practice.retryNumber}`} prefix="Answer: " value={orchestration.commandBuffer} onChange={(answer) => dispatch({ type: "practiceAnswerChanged", answer })} width={width} focus={practice.feedback === null} inputKey={`${practice.phase}-${practice.index}-${practice.retryNumber}`} /><Text>{padLine("", width)}</Text><Text color={practice.error || practice.feedback === "Incorrect!" ? ERROR_COLOR : SUCCESS_COLOR}>{padLine(practice.error ?? [practice.feedback, statusMessage].filter(Boolean).join(" "), width)}</Text>{hintBar}</Box>;
}
