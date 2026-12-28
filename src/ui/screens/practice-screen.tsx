import React, { useEffect, useLayoutEffect, useRef, useState } from "react";
import { Box, Text, useInput } from "ink";
import { WorkbookRow } from "../../data/db.js";
import { fitTagBadges, visibleAssignedTagGroups } from "../../domain/tag-display.js";
import { CaretInputLine } from "../components/text-input.js";
import { createInitialState } from "../../state/orchestration.js";
import { practiceReviewSoon, practiceStar } from "../../state/practice-session.js";
import { REVIEW_SOON_DAYS, STARRED_REVIEW_DAYS } from "../../domain/calendar.js";
import { createOrchestrationController } from "../../state/ink-orchestration.js";
import { type TtsProvider } from "../../tts/tts.js";
import { ttsHint, ttsTargetForKey } from "../../tts/tts-target.js";
import { truncate, displayWidth, centerLine, padLine, rightLine } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, TAG_BADGE_COLOR } from "../theme.js";
import { orchestrationCapabilities } from "../services.js";
import { useTtsPlayback } from "../use-tts-playback.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { usableRows } from "../viewport.js";
import { EntryDetails } from "../components/entry-details.js";
import { hintLines, type KeyHint } from "../components/setting-rows.js";

const QUESTION_FIXED_ROWS = 9;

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

  if (practice.phase === "saveFailed") return <Box flexDirection="column"><Text color="red">{practice.error}</Text><Text>Enter retries saving | Esc discards results</Text></Box>;
  if (practice.phase === "empty") return <Box flexDirection="column"><Text>{practice.error ?? `No entries available in ${workbook.name}.`}</Text><Text color={AUXILIARY_TEXT_COLOR}>Press Enter or Esc to return.</Text></Box>;
  if (practice.phase === "done") return <Box flexDirection="column"><Text color="cyan" bold>{centerLine(`Practice - ${workbook.name}`, width)}</Text><Text>{padLine("", width)}</Text><Text color="green">{padLine(`Final initial-round score: ${practice.score}/${practice.candidates.length}`, width)}</Text><Text>{padLine("Press Enter to return.", width)}</Text></Box>;
  const starred = practiceStar(practice);
  const starHint = starred === null ? null : `Ctrl+T ${starred ? "unstar" : "star"}`;
  const starMessage = starred ? `★ Starred. Next test in ${STARRED_REVIEW_DAYS} days. A mistake removes the star.` : starred === false && current?.starred ? "Star removed." : "";
  const reviewSoon = practiceReviewSoon(practice);
  const markHints: KeyHint[] = [
    ...(starHint ? [starHint] : []),
    ...(reviewSoon === null ? [] : [reviewSoon ? "Ctrl+R unmark" : ["Ctrl+R review soon", "Ctrl+R soon"] as const]),
  ];
  const markMessage = reviewSoon ? `△ Marked. Next test in ${REVIEW_SOON_DAYS} days, before other words.` : starMessage;
  const playHint = ttsHint(workbook, (code) => tts.supports(code));
  if (practice.phase === "detail" && current) return <Box flexDirection="column">
    <EntryDetails workbook={workbook} entry={current} tagTypes={tagTypes} width={width} maxRows={usableRows(height) - 1 - (markMessage ? 1 : 0) - (audioMessage ? 1 : 0)} />
    {markMessage ? <Text color="green">{padLine(markMessage, width)}</Text> : null}
    {audioMessage ? <Text color="red">{padLine(audioMessage, width)}</Text> : null}
    <Text color={AUXILIARY_TEXT_COLOR}>{centerLine(hintLines([...(playHint ? [[playHint, "P/1-5 play | S stop"] as const] : []), ...markHints, "Enter / Esc back"], width)[0], width)}</Text>
  </Box>;
  const roundLabel = practice.phase === "retry" ? `Retry round ${practice.retryNumber} - Question ${practice.index + 1}/${practice.retryRound.length}` : `Question ${practice.index + 1}/${practice.candidates.length}`;
  const visibleTagGroups = current ? visibleAssignedTagGroups(current, tagTypes).slice(0, Math.max(0, usableRows(height) - QUESTION_FIXED_ROWS)) : [];
  const practiceHint = practice.feedback === "Incorrect!" ? "Tab / Backspace retry | Enter view details | Esc cancels" : practice.feedback === "Correct!" ? hintLines([...markHints, ["Tab view details", "Tab details"], "Enter continues", "Esc cancels"], width)[0] : "Tab cycle meanings | Enter submits | Esc cancels";
  return <Box flexDirection="column"><Text color="cyan" bold>{centerLine(`Practice - ${workbook.name}`, width)}</Text><Text color={AUXILIARY_TEXT_COLOR}>{padLine(roundLabel, width)}</Text><Text>{padLine("", width)}</Text><Text>{padLine(`${workbook.meaningAttributes[practice.meaningIndex]?.label ?? "Primary Meaning"}: ${current?.meanings[practice.meaningIndex] || "-"}`, width)}</Text>{visibleTagGroups.map((group) => <PracticeTagLine key={group.typeId} typeName={group.typeName} tagNames={group.tagNames} width={width} />)}<Text>{padLine("", width)}</Text><CaretInputLine key={`${practice.phase}-${practice.index}-${practice.retryNumber}`} prefix="Answer: " value={orchestration.commandBuffer} onChange={(answer) => dispatch({ type: "practiceAnswerChanged", answer })} width={width} focus={practice.feedback === null} inputKey={`${practice.phase}-${practice.index}-${practice.retryNumber}`} /><Text>{padLine("", width)}</Text><Text color={practice.error || practice.feedback === "Incorrect!" ? "red" : "green"}>{padLine(practice.error ?? [practice.feedback, markMessage].filter(Boolean).join(" "), width)}</Text><Text color={AUXILIARY_TEXT_COLOR}>{rightLine(practiceHint, width)}</Text></Box>;
}
