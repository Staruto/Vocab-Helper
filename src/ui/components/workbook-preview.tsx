import React, { useMemo } from "react";
import { Text } from "ink";
import type { WorkbookSummary } from "../../data/db.js";
import { localCalendarDay } from "../../domain/calendar.js";
import { buildKnowledge, buildWorkbookProgress, countWords, knowledgeText, packKnowledge } from "../display/workbook-display.js";
import { buildPracticeProfile } from "../display/profile-display.js";
import { backend } from "../services.js";
import { displayWidth, truncate } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR } from "../theme.js";
import { PracticeCalendar } from "./practice-calendar.js";
import { ProgressText } from "./progress-text.js";

const CALENDAR_ROWS = 8;
const days = (count: number): string => `${count} ${count === 1 ? "day" : "days"}`;

function Fact({ label, children }: { label: string; children: React.ReactNode }): JSX.Element {
  return <Text wrap="truncate-end"><Text color={AUXILIARY_TEXT_COLOR}>{label.padEnd(12)}</Text>{children}</Text>;
}

/** A workbook's progress at a glance. Beside the list, it leaves out the word total and today's progress shown there. Parts that do not fit in `rows` are left out, starting with the last. */
export function WorkbookPreview({ workbook, besideList, width, rows }: { workbook: WorkbookSummary; besideList: boolean; width: number; rows: number }): JSX.Element {
  const today = localCalendarDay();
  const history = useMemo(() => backend.listDailyPractice(workbook.id), [workbook, today]);
  const profile = useMemo(() => buildPracticeProfile(history, width, today), [history, width, today]);
  const { wordCount, dueCount, newCount, dailyGoal, todayPracticeCount } = workbook;
  const { bar, color } = buildWorkbookProgress(workbook);
  const name = truncate(workbook.name, width);
  const about = `  ${workbook.vocabularyLabel}${besideList ? "" : ` · ${wordCount ? countWords(wordCount) : "No words yet"}`}`;
  const knowledge = buildKnowledge(workbook, width);
  const legend = packKnowledge(knowledge, width);
  const blank = <Text>{" "}</Text>;
  const empty = wordCount === 0;

  const spaced = rows >= 9; // A blank row under the name.
  let left = rows - (empty ? 2 : 3) - (besideList ? 0 : 1) - (spaced ? 1 : 0);
  const fits = (needed: number): boolean => {
    if (left < needed) return false;
    left -= needed;
    return true;
  };
  const showKnowledge = !empty && fits(legend.length + 3);
  const showCalendar = fits(CALENDAR_ROWS + 1);

  return <>
    <Text><Text color="white" bold>{name}</Text>{displayWidth(name + about) <= width ? <Text color={AUXILIARY_TEXT_COLOR}>{about}</Text> : null}</Text>
    {spaced ? blank : null}
    {besideList ? null : <Fact label="Today"><ProgressText text={dailyGoal === null ? countWords(todayPracticeCount) : `${todayPracticeCount} of ${dailyGoal} ${bar}`} color={color} /></Fact>}
    {empty ? <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">Open it and use /add or /import to add words.</Text> : <>
      <Fact label="To review"><Text color="white">{dueCount ? countWords(dueCount) : "nothing"}{newCount ? ` · ${newCount} new` : ""}</Text></Fact>
      <Fact label="Streak"><Text color="white">{days(profile.streaks.current)} · longest {profile.streaks.longest}</Text></Fact>
    </>}
    {showKnowledge ? <>
      {blank}
      <Text color={AUXILIARY_TEXT_COLOR}>How well you know them</Text>
      <Text>{knowledge.map((part) => <Text key={part.label} color={part.color}>{"█".repeat(part.cells)}</Text>)}</Text>
      {legend.map((line) => <Text key={line[0].label}>
        {line.map((part, index) => <React.Fragment key={part.label}>{index > 0 ? "  " : ""}<Text color={part.color}>■</Text> {knowledgeText(part)}</React.Fragment>)}
      </Text>)}
    </> : null}
    {showCalendar ? <>
      {blank}
      <PracticeCalendar profile={profile} width={width} />
    </> : null}
  </>;
}
