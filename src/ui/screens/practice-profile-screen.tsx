import { isDeepStrictEqual } from "node:util";
import { useEffect, useMemo, useState } from "react";
import { Box, useInput } from "ink";
import type { WorkbookRow } from "../../data/db.js";
import { addCalendarDays, localCalendarDay } from "../../domain/calendar.js";
import { EntryPageRow } from "../components/entry-details.js";
import { HintBar, type KeyHint } from "../components/hint-bar.js";
import { PageTitle } from "../components/page-title.js";
import { BlankRows, CenteredRow } from "../components/practice-question.js";
import { buildPracticeProfile } from "../display/profile-display.js";
import { COMING_DAYS, profileLayout, profileRows, profileSummary, SCORE_DAYS } from "../display/profile-page.js";
import { backend } from "../services.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { usableRows } from "../viewport.js";

const FIXED_ROWS = 3; // Title, summary, and key hints.
const MAX_TOP_ROWS = 4;

/** A workbook's progress: its words by tier, test scores, coming reviews, and practice days. Space hides the chart of coming reviews and makes the calendar longer, and Tab shows the next workbook; Esc always goes back to the one that is open. */
export function PracticeProfileScreen({ workbook: openWorkbook, onCancel, onQuit }: { workbook: WorkbookRow; onCancel: () => void; onQuit: () => void }): JSX.Element {
  const { width, height } = useTerminalSize();
  const [today, setToday] = useState(() => localCalendarDay());
  const [workbookId, setWorkbookId] = useState(openWorkbook.id);
  const [showChart, setShowChart] = useState(() => backend.getProfileChartEnabled());
  const workbooks = useMemo(() => backend.listWorkbooks(), [today]);
  const index = workbooks.findIndex(({ id }) => id === workbookId);
  const workbook = workbooks[index];
  const history = useMemo(() => backend.listDailyPractice(workbookId), [workbookId, today]);
  const scores = useMemo(() => backend.listTypeScores(workbookId, addCalendarDays(today, 1 - SCORE_DAYS), today), [workbookId, today]);
  const coming = useMemo(() => backend.listComingReviews(workbookId, today, COMING_DAYS), [workbookId, today]);
  useEffect(() => {
    const timer = setInterval(() => setToday(localCalendarDay()), 30_000);
    return () => clearInterval(timer);
  }, []);

  const room = usableRows(height) - FIXED_ROWS;
  const page = (chart: boolean) => {
    const layout = profileLayout(width, chart);
    return profileRows({ workbook, profile: buildPracticeProfile(history, layout.calendarWidth, today), scores, coming, today }, layout, room);
  };
  const rows = page(showChart);
  const canSwitch = !isDeepStrictEqual(rows, page(!showChart)); // Small windows may have room for neither the chart nor a longer calendar.
  useInput((input, key) => {
    if (key.ctrl && input === "c") onQuit();
    else if (key.escape) onCancel();
    else if (input === " " || input === "\u3000") { if (canSwitch) setShowChart(backend.setProfileChartEnabled(!showChart)); } // A Japanese keyboard types a wide space.
    else if (key.tab) setWorkbookId(workbooks[(index + (key.shift ? workbooks.length - 1 : 1)) % workbooks.length].id);
  });

  const pageWidth = profileLayout(width, showChart).width;
  const free = room - rows.length;
  const spaced = free >= 2; // A blank row above and below the content.
  const margin = Math.floor((width - pageWidth) / 2);
  const hints: KeyHint[] = [...(canSwitch ? [showChart ? "Space hide review chart" : "Space show review chart"] : []), ...(workbooks.length > 1 ? [["Tab next workbook", "Tab next"] as const] : []), "Esc back"];
  return <Box flexDirection="column">
    <BlankRows count={spaced ? Math.min(MAX_TOP_ROWS, Math.floor((free - 2) / 4)) : 0} />
    <PageTitle text={`Profile - ${workbook.name}`} width={width} />
    <CenteredRow spans={profileSummary(workbook)} width={width} />
    <BlankRows count={spaced ? 1 : 0} />
    <Box flexDirection="column" marginLeft={margin}>
      {rows.map((spans, row) => <EntryPageRow key={row} spans={spans} />)}
      <BlankRows count={spaced ? 1 : 0} />
      <HintBar hints={hints} width={pageWidth} />
    </Box>
  </Box>;
}
