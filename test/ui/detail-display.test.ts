import assert from "node:assert/strict";
import test from "node:test";
import { adjacentEntryId, buildDetailSections, buildReviewFields, detailNavigationLabel } from "../../src/ui/display/detail-display.js";
import { EntryRow, WorkbookRow } from "../../src/data/db.js";

const workbook = {
  id: 1,
  vocabularyLabel: "Word",
  meaningAttributes: [{ key: "meaning_1", label: "Meaning", role: "meaning", position: 1, languageCode: null, required: true, visible: true }],
  metadataAttributes: [{ key: "note", label: "Note", role: "optional", position: 1, languageCode: null, required: false, visible: true }],
} as unknown as WorkbookRow;
const entry = {
  id: 2, workbookId: 1, vocabulary: "travel", meaning: "to travel", meanings: ["to travel"], kanaText: null,
  attributes: { note: "" }, tags: [{ id: 10, tagTypeId: 1, name: "verb" }], createdAt: "2026-01-01", updatedAt: "2026-01-01",
  testCount: 0, errorCount: 0, tier: "gray", correctStreak: 0, starred: false, reviewSoon: false, lastTested: null, nextTestDeadline: null,
} satisfies EntryRow;

test("Review shows date-only deadlines and missing learning dates", () => {
  assert.deepEqual(buildReviewFields(entry).slice(-2), [
    { key: "Last tested", value: "Never" },
    { key: "Next deadline", value: "—" },
  ]);
  assert.deepEqual(buildReviewFields({ ...entry, lastTested: "2026-10-25", nextTestDeadline: "2026-11-09" }).slice(-2), [
    { key: "Last tested", value: "2026-10-25" },
    { key: "Next deadline", value: "2026-11-09" },
  ]);
  const legacyDate = new Date(2026, 9, 25, 23, 30).toISOString();
  assert.equal(buildReviewFields({ ...entry, nextTestDeadline: legacyDate }).at(-1)?.value, "2026-10-25");
});

test("Review shows the correct streak, with advice to star from 3 and 5 on", () => {
  const inARow = (correctStreak: number, starred = false) =>
    buildReviewFields({ ...entry, testCount: 9, tier: "green", correctStreak, starred }).find((field) => field.key === "In a row")?.value;
  assert.deepEqual([0, 2, 3, 4, 5, 9].map((streak) => inARow(streak)), [
    "0 correct", "2 correct", "3 correct · consider a star", "4 correct · consider a star",
    "5 correct · you know this well, star it", "9 correct · you know this well, star it",
  ]);
  assert.equal(inARow(5, true), "5 correct");
  const longerWaits = (correctStreak: number) => buildReviewFields({ ...entry, testCount: 9, tier: "green", correctStreak }, true)[2].value;
  assert.deepEqual([3, 5].map(longerWaits), ["3 correct · consider a star", "5 correct · you know this well"]);
});

test("detail sections preserve fields, use an em dash for empty optionals, and filter tags by visibility", () => {
  const sections = buildDetailSections(workbook, entry, [
    { id: 1, workbookId: 1, name: "Part of Speech", position: 1, visible: true, tags: [{ id: 10, tagTypeId: 1, name: "verb" }] },
    { id: 2, workbookId: 1, name: "Hidden", position: 2, visible: false, tags: [{ id: 11, tagTypeId: 2, name: "internal" }] },
  ]);
  assert.deepEqual(sections.meanings, [{ key: "Meaning", value: "to travel" }]);
  assert.deepEqual(sections.attributes, [{ key: "Note", value: "—" }]);
  assert.deepEqual(sections.tags, [{ typeId: 1, typeName: "Part of Speech", tagNames: ["verb"] }]);
});

test("adjacent entry lookup follows list order and stops at boundaries", () => {
  const entries = [{ id: 10 }, { id: 20 }, { id: 30 }] as EntryRow[];
  assert.equal(adjacentEntryId(entries, 20, "previous"), 10);
  assert.equal(adjacentEntryId(entries, 20, "next"), 30);
  assert.equal(adjacentEntryId(entries, 10, "previous"), null);
  assert.equal(adjacentEntryId(entries, 30, "next"), null);
});

test("detail navigation labels use neighboring vocabulary and arrows", () => {
  assert.equal(detailNavigationLabel({ vocabulary: "learn" } as EntryRow, "previous"), "← learn");
  assert.equal(detailNavigationLabel({ vocabulary: "review" } as EntryRow, "next"), "review →");
  assert.equal(detailNavigationLabel(null, "previous"), "←");
  assert.equal(detailNavigationLabel(null, "next"), "→");
});
