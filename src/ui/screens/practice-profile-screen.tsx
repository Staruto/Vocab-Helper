import React, { useEffect, useMemo, useState } from "react";
import { Box, Text, useInput, useStdout } from "ink";
import { WorkbookRow } from "../../data/db.js";
import { localCalendarDay } from "../../domain/calendar.js";
import { buildPracticeProfile } from "../display/profile-display.js";
import { backend } from "../services.js";
import { centerLine, padLine } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, GRAY_TIER_COLOR, YELLOW_TIER_COLOR } from "../theme.js";

export function PracticeProfileScreen({ workbook, onCancel, onQuit }: { workbook: WorkbookRow; onCancel: () => void; onQuit: () => void }): JSX.Element {
  const { stdout } = useStdout();
  const [width, setWidth] = useState(() => stdout?.columns ?? 80);
  const [today, setToday] = useState(() => localCalendarDay());
  const history = useMemo(() => backend.listDailyPractice(workbook.id), [workbook.id, today]);
  const profile = useMemo(() => buildPracticeProfile(history, width, today), [history, width, today]);
  useEffect(() => {
    const resize = () => setWidth(stdout?.columns ?? 80);
    stdout?.on("resize", resize);
    const timer = setInterval(() => setToday(localCalendarDay()), 30_000);
    return () => { stdout?.off("resize", resize); clearInterval(timer); };
  }, [stdout]);
  useInput((input, key) => {
    if (key.ctrl && input === "c") onQuit();
    else if (key.escape) onCancel();
  });
  const notes = [
    `Current streak: ${profile.streaks.current} days | Longest streak: ${profile.streaks.longest} days`,
    `Current daily goal: ${workbook.dailyGoal ?? "No goal"}${workbook.dailyGoal != null ? " words" : ""}`,
    `Any practice counts for the streak.`,
  ];
  return <Box flexDirection="column">
    <Text color="cyan" bold>{centerLine(`Profile - ${workbook.name}`, width)}</Text>
    <Text>{padLine("", width)}</Text>
    <Text color={AUXILIARY_TEXT_COLOR}>{padLine(profile.monthLabels, width)}</Text>
    {profile.rows.map((row) => <Text key={row.label}>
      <Text color={AUXILIARY_TEXT_COLOR}>{row.label}{" "}</Text>
      {row.cells.map((cell, index) => <React.Fragment key={cell.day}>{index > 0 ? " " : ""}<Text color={cell.color}>{cell.symbol}</Text></React.Fragment>)}
    </Text>)}
    <Text>{padLine("", width)}</Text>
    <Text><Text color={GRAY_TIER_COLOR}>· No practice</Text>{"  "}<Text color={YELLOW_TIER_COLOR}>█ Below goal</Text>{"  "}<Text color="green">█ Goal met</Text></Text>
    <Text>{padLine("", width)}</Text>
    {notes.map((note, index) => <Text key={note} color={index === 2 ? AUXILIARY_TEXT_COLOR : undefined}>{note}</Text>)}
    <Text>{padLine("", width)}</Text>
    <Text color={AUXILIARY_TEXT_COLOR} italic>{centerLine("Esc return", width)}</Text>
  </Box>;
}
