import React, { useEffect, useMemo, useState } from "react";
import { Box, Text, useInput } from "ink";
import { WorkbookRow } from "../../data/db.js";
import { addCalendarDays, localCalendarDay } from "../../domain/calendar.js";
import { EntryPageRow } from "../components/entry-details.js";
import { HintBar } from "../components/hint-bar.js";
import { PageTitle } from "../components/page-title.js";
import { PracticeCalendar } from "../components/practice-calendar.js";
import { SCORE_BAR_WIDTH, SCORE_LABEL_WIDTH, TypeScoreText } from "../components/type-score-text.js";
import type { EntrySpan } from "../display/entry-rows.js";
import { buildPracticeProfile } from "../display/profile-display.js";
import { backend } from "../services.js";
import { wrapSpans } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, GRAY_TIER_COLOR, GREEN_TIER_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { usableRows } from "../viewport.js";

/** Days that the scores of the test types cover, with today. */
const SCORE_DAYS = 30;
const PERCENT_WIDTH = 6;
const FIXED_ROWS = 10; // Title, calendar, and key hints.
const LEGEND: EntrySpan[] = [
  { text: "· No practice", color: GRAY_TIER_COLOR }, { text: "  " }, { text: "█ Below goal", color: YELLOW_TIER_COLOR }, { text: "  " }, { text: "█ Goal met", color: GREEN_TIER_COLOR },
];

export function PracticeProfileScreen({ workbook, onCancel, onQuit }: { workbook: WorkbookRow; onCancel: () => void; onQuit: () => void }): JSX.Element {
  const { width, height } = useTerminalSize();
  const [today, setToday] = useState(() => localCalendarDay());
  const history = useMemo(() => backend.listDailyPractice(workbook.id), [workbook.id, today]);
  const profile = useMemo(() => buildPracticeProfile(history, width, today), [history, width, today]);
  const scores = useMemo(() => backend.listTypeScores(workbook.id, addCalendarDays(today, 1 - SCORE_DAYS), today), [workbook.id, today]);
  useEffect(() => {
    const timer = setInterval(() => setToday(localCalendarDay()), 30_000);
    return () => clearInterval(timer);
  }, []);
  useInput((input, key) => {
    if (key.ctrl && input === "c") onQuit();
    else if (key.escape) onCancel();
  });
  const notes: EntrySpan[][] = [
    [{ text: `Current streak: ${profile.streaks.current} days | Longest streak: ${profile.streaks.longest} days` }],
    [{ text: `Current daily goal: ${workbook.dailyGoal ?? "No goal"}${workbook.dailyGoal != null ? " words" : ""}` }],
    [{ text: "Any practice counts for the streak.", color: AUXILIARY_TEXT_COLOR }],
  ];
  const wrap = (texts: EntrySpan[][]): EntrySpan[][] => texts.flatMap((spans) => wrapSpans(spans, width));
  const scoreRows = scores.length ? scores.length + 1 : 0; // With a heading.
  const gaps = scoreRows ? 5 : 4;
  const full = FIXED_ROWS + wrap([LEGEND]).length + wrap(notes).length + scoreRows + gaps <= usableRows(height);
  // A short terminal gives up the blank rows, the last note, and long lines, and then the scores.
  const [legendRows, noteRows] = full ? [wrap([LEGEND]), wrap(notes)] : [[LEGEND], notes.slice(0, 2)];
  const showScores = scoreRows > 0 && FIXED_ROWS + legendRows.length + noteRows.length + scoreRows <= usableRows(height);
  const blank = full ? <Text> </Text> : null;
  const text = (rows: EntrySpan[][]): JSX.Element => <>{rows.map((spans, index) => <EntryPageRow key={index} spans={spans} />)}</>;
  return <Box flexDirection="column">
    <PageTitle text={`Profile - ${workbook.name}`} width={width} />
    {blank}
    <PracticeCalendar profile={profile} width={width} />
    {blank}
    {text(legendRows)}
    {blank}
    {text(noteRows)}
    {showScores ? <>
      {blank}
      <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">Right the first time, last {SCORE_DAYS} days</Text>
      {scores.map((score) => <Text key={score.type} wrap="truncate-end">
        <TypeScoreText score={score} barWidth={Math.max(0, Math.min(SCORE_BAR_WIDTH, width - SCORE_LABEL_WIDTH * 2 - PERCENT_WIDTH))} />{`${Math.round(score.right / score.total * 100)}%`.padStart(PERCENT_WIDTH)}
      </Text>)}
    </> : null}
    {blank}
    <HintBar hints={["Esc back"]} width={width} />
  </Box>;
}
