import assert from "node:assert/strict";
import { test } from "node:test";
import type { WorkbookSummary } from "../../src/data/db.js";
import { addCalendarDays } from "../../src/domain/calendar.js";
import type { EntrySpan } from "../../src/ui/display/entry-rows.js";
import { buildPracticeProfile } from "../../src/ui/display/profile-display.js";
import { profileLayout, profileRows, profileSummary, reviewChart, type ProfileContent } from "../../src/ui/display/profile-page.js";
import { displayWidth } from "../../src/ui/text-layout.js";
import { STARRED_COLOR } from "../../src/ui/theme.js";

const TODAY = "2026-12-31";
const textOf = (row: EntrySpan[]): string => row.map(({ text }) => text).join("");
const counts = { wordCount: 768, newCount: 0, yellowCount: 116, redCount: 6, starredCount: 38, dueCount: 422, dailyGoal: 30, todayPracticeCount: 30 };
const workbook = (changes: Partial<typeof counts> | { dailyGoal: null } = {}) => ({ ...counts, ...changes }) as WorkbookSummary;
const coming = [51, 42, 21, 20, 21, 34, 26, 8, 15, 21, 18, 12, 12, 14];

function rows(columns: number, maxRows: number, content: Partial<ProfileContent> = {}, showChart = true): string[] {
  const layout = profileLayout(columns, showChart);
  const history = Array.from({ length: 66 }, (_, index) => ({ day: addCalendarDays(TODAY, -index), practiceCount: index === 1 ? 45 : 30, goalSnapshot: 30 }));
  return profileRows({
    workbook: workbook(), profile: buildPracticeProfile(history, layout.calendarWidth, TODAY), coming, today: TODAY,
    scores: [{ type: "meaning", right: 3, total: 4 }, { type: "sentence", right: 1, total: 2 }, { type: "listening", right: 1, total: 1 }], ...content,
  }, layout, maxRows).map(textOf);
}

test("the profile has two columns where both fit, and is never wider than a test", () => {
  assert.deepEqual(profileLayout(182, true), { width: 124, leftWidth: 69, rightWidth: 50, calendarWidth: 50, showChart: true });
  assert.deepEqual(profileLayout(104, true), { width: 100, leftWidth: 55, rightWidth: 40, calendarWidth: 40, showChart: true });
  assert.deepEqual(profileLayout(103, true), { width: 99, leftWidth: 0, rightWidth: 99, calendarWidth: 99, showChart: true });
  assert.equal(profileLayout(3, true).width, 1);
  assert.deepEqual(profileLayout(182, false), { width: 124, leftWidth: 69, rightWidth: 50, calendarWidth: 124, showChart: false });
});

test("starred words are a part of the bar, in their own color", () => {
  const layout = profileLayout(182, true);
  const [, bar, legend] = profileRows({ workbook: workbook(), profile: buildPracticeProfile([], 50, TODAY), coming, scores: [], today: TODAY }, layout, 40);
  assert.deepEqual(bar[0], { text: "███", color: STARRED_COLOR });
  assert.match(textOf(legend), /^■ 38 starred {2}■ 608 no mistakes {2}■ 116 1-2 mistakes {2}■ 6 3\+ mistakes/);
  assert.match(rows(182, 40, { workbook: workbook({ starredCount: 0 }) })[2], /^■ 646 no mistakes/);
});

test("the chart puts each day's number on its bar", () => {
  assert.deepEqual(reviewChart([6, 3, 0], TODAY, 11).map(textOf), [
    " 6         ",
    "███        ",
    "███        ",
    "███  3     ",
    "███ ███    ",
    "███ ███    ",
    "███ ███  0 ",
    "Fri Sat Sun",
    " 1   2   3 ",
  ]);
  assert.match(textOf(reviewChart([48, 1], TODAY, 9)[6]), /^████ ▁▁▁▁$/);
  assert.deepEqual(reviewChart([0, 0], TODAY, 80), []);
  assert.equal(textOf(reviewChart(coming, TODAY, 20).at(-2)!), "Fri Sat Sun Mon Tue"); // As many days as fit.
});

test("the profile fits any terminal, and leaves out the least important parts first", () => {
  for (const showChart of [true, false]) {
    for (const columns of [20, 40, 60, 80, 103, 104, 130, 182]) {
      for (let maxRows = 1; maxRows <= 45; maxRows++) {
        const page = rows(columns, maxRows, {}, showChart);
        assert.ok(page.length <= maxRows, `${page.length} of ${maxRows} rows at ${columns} columns`);
      }
    }
    for (const columns of [60, 80, 104, 130, 182]) assert.ok(rows(columns, 45, {}, showChart).every((row) => displayWidth(row) <= profileLayout(columns, showChart).width), `${columns} columns`);
  }
  const has = (columns: number, maxRows: number, showChart = true) => ["422 waiting", "66 days in a row", "How well", "Right the first", "Mon ", "1.5× or more", "51"].map((part) => rows(columns, maxRows, {}, showChart).some((row) => new RegExp(part).test(row)));
  assert.deepEqual(has(182, 20), [true, true, true, true, true, true, true]);
  assert.deepEqual(has(182, 8), [true, true, true, true, false, false, false]);
  assert.deepEqual(has(80, 40), [true, true, true, true, true, true, true]);
  assert.deepEqual(has(80, 20), [true, true, true, true, true, true, false]);
  assert.deepEqual(has(80, 19), [true, true, true, true, true, false, false]);
  assert.deepEqual(has(80, 11), [true, true, true, true, false, false, false]);
  assert.deepEqual(has(80, 4), [true, true, false, false, false, false, false]);
  assert.deepEqual(has(182, 16, false), [true, true, true, true, true, true, false]);
  assert.deepEqual(has(182, 15, false), [true, true, true, true, true, false, false]);
  assert.deepEqual(has(182, 14, false), [true, true, true, true, false, false, false]);
  assert.deepEqual(has(182, 4, false), [true, true, false, false, false, false, false]);
});

test("without the chart, the calendar is as long as it gets, and everything else stays", () => {
  const monday = (page: string[]): string => page.find((row) => row.includes("Mon ·"))!;
  const weeks = (page: string[]): number => monday(page).slice(monday(page).indexOf("Mon")).match(/[·■]/g)!.length;
  const withChart = rows(182, 40), without = rows(182, 40, {}, false);
  assert.deepEqual([weeks(withChart), weeks(without)], [23, 53]);
  assert.match(monday(without), /^Mon /); // Across the page, below both columns.
  assert.deepEqual(without.slice(0, 9).map((row) => row.split("│")[0].trim()), [
    "How well you know them", "█".repeat(69), "■ 38 starred  ■ 608 no mistakes  ■ 116 1-2 mistakes  ■ 6 3+ mistakes", "",
    "Coming up for review", "422 waiting · 315 more in the next 14 days", "", "Days you practiced", "66 days in a row · your longest so far",
  ]);
  assert.equal(weeks(rows(80, 40)), weeks(rows(80, 40, {}, false))); // One column is as wide either way.
});

test("the profile says what is missing in a workbook without practice or words", () => {
  const empty = { coming: coming.map(() => 0), scores: [], profile: buildPracticeProfile([], 50, TODAY) };
  const text = rows(182, 40, { ...empty, workbook: workbook({ wordCount: 0, yellowCount: 0, redCount: 0, starredCount: 0, dueCount: 0 }) }).join("\n");
  for (const part of [/No words yet\. Use \/add or \/import/, /No tests in that time/, /Nothing waiting · no more in the next 14 days/, /No practice yet/]) assert.match(text, part);
  const old = buildPracticeProfile([{ day: "2026-10-27", practiceCount: 15, goalSnapshot: 30 }], 50, TODAY);
  assert.match(rows(182, 40, { profile: old }).join("\n"), /No practice today or yesterday · longest 1 day in a row/);
});

test("the summary shows today's progress, with a bar only where there is a goal", () => {
  assert.equal(textOf(profileSummary(workbook({ todayPracticeCount: 15 }))), "768 words · today 15 of 30 ━━━━━─────");
  assert.equal(textOf(profileSummary(workbook({ dailyGoal: null }))), "768 words · today 30");
});
