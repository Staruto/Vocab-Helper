import assert from "node:assert/strict";
import test from "node:test";
import { adjacentEntryId, detailNavigationLabel, starAdviceText } from "../../src/ui/display/detail-display.js";
import type { EntryRow } from "../../src/data/db.js";

test("a streak advises a star from 3 and 5 on", () => {
  const advice = (correctStreak: number, longerWaits = false, starred = false) => starAdviceText({ correctStreak, starred }, longerWaits);
  assert.deepEqual([0, 2, 3, 4, 5, 9].map((streak) => advice(streak)), ["", "", "consider a star", "consider a star", "you know this well, star it", "you know this well, star it"]);
  assert.equal(advice(5, false, true), "");
  assert.deepEqual([3, 5].map((streak) => advice(streak, true)), ["consider a star", "you know this well"]);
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
