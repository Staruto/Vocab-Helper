import React, { useEffect, useMemo, useState } from "react";
import { Box, Text, useInput } from "ink";
import { WorkbookRow } from "../../data/db.js";
import { localCalendarDay } from "../../domain/calendar.js";
import { buildPracticeProfile } from "../display/profile-display.js";
import { backend } from "../services.js";
import { centerLine, padLine } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, GRAY_TIER_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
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
    <Text color="cyan" bold>{centerLine(`Profile - ${workbook.name}`, width)}</Text>
    {blank}
    <Text color={AUXILIARY_TEXT_COLOR}>{padLine(profile.monthLabels, width)}</Text>
    {profile.rows.map((row) => <Text key={row.label}>
      <Text color={AUXILIARY_TEXT_COLOR}>{row.label}{" "}</Text>
      {row.cells.map((cell, index) => <React.Fragment key={cell.day}>{index > 0 ? " " : ""}<Text color={cell.color}>{cell.symbol}</Text></React.Fragment>)}
    </Text>)}
    {blank}
    <Text wrap={compact ? "truncate" : "wrap"}><Text color={GRAY_TIER_COLOR}>· No practice</Text>{"  "}<Text color={YELLOW_TIER_COLOR}>█ Below goal</Text>{"  "}<Text color="green">█ Goal met</Text></Text>
    {blank}
    {notes.map((note, index) => <Text key={note} wrap={compact ? "truncate" : "wrap"} color={index === 2 ? AUXILIARY_TEXT_COLOR : undefined}>{note}</Text>)}
    {blank}
    <Text color={AUXILIARY_TEXT_COLOR} italic>{centerLine("Esc return", width)}</Text>
  </Box>;
}
