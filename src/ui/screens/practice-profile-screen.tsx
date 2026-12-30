import React, { useEffect, useMemo, useState } from "react";
import { Box, Text, useInput } from "ink";
import { WorkbookRow } from "../../data/db.js";
import { localCalendarDay } from "../../domain/calendar.js";
import { HintBar } from "../components/hint-bar.js";
import { PageTitle } from "../components/page-title.js";
import { PracticeCalendar } from "../components/practice-calendar.js";
import { buildPracticeProfile } from "../display/profile-display.js";
import { backend } from "../services.js";
import { padLine } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, GRAY_TIER_COLOR, GREEN_TIER_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
import { useTerminalSize } from "../use-terminal-size.js";

const MIN_FULL_HEIGHT = 22; // Leaves room for notes that wrap in narrow terminals.

export function PracticeProfileScreen({ workbook, onCancel, onQuit }: { workbook: WorkbookRow; onCancel: () => void; onQuit: () => void }): JSX.Element {
  const { width, height } = useTerminalSize();
  const compact = height < MIN_FULL_HEIGHT;
  const [today, setToday] = useState(() => localCalendarDay());
  const history = useMemo(() => backend.listDailyPractice(workbook.id), [workbook.id, today]);
  const profile = useMemo(() => buildPracticeProfile(history, width, today), [history, width, today]);
  useEffect(() => {
    const timer = setInterval(() => setToday(localCalendarDay()), 30_000);
    return () => clearInterval(timer);
  }, []);
  useInput((input, key) => {
    if (key.ctrl && input === "c") onQuit();
    else if (key.escape) onCancel();
  });
  const notes = [
    `Current streak: ${profile.streaks.current} days | Longest streak: ${profile.streaks.longest} days`,
    `Current daily goal: ${workbook.dailyGoal ?? "No goal"}${workbook.dailyGoal != null ? " words" : ""}`,
    ...(compact ? [] : ["Any practice counts for the streak."]),
  ];
  const blank = compact ? null : <Text>{padLine("", width)}</Text>;
  return <Box flexDirection="column">
    <PageTitle text={`Profile - ${workbook.name}`} width={width} />
    {blank}
    <PracticeCalendar profile={profile} width={width} />
    {blank}
    <Text wrap={compact ? "truncate" : "wrap"}><Text color={GRAY_TIER_COLOR}>· No practice</Text>{"  "}<Text color={YELLOW_TIER_COLOR}>█ Below goal</Text>{"  "}<Text color={GREEN_TIER_COLOR}>█ Goal met</Text></Text>
    {blank}
    {notes.map((note, index) => <Text key={note} wrap={compact ? "truncate" : "wrap"} color={index === 2 ? AUXILIARY_TEXT_COLOR : undefined}>{note}</Text>)}
    {blank}
    <HintBar hints={["Esc back"]} width={width} />
  </Box>;
}
