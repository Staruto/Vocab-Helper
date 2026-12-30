import assert from "node:assert/strict";
import test from "node:test";
import type { WorkbookRow } from "../../src/data/db.js";
import { hintLines } from "../../src/ui/components/hint-bar.js";
import { markHints, playHints } from "../../src/ui/entry-hints.js";

test("key hints shorten from the left and give up the middle before the last one", () => {
  const hints = [["↑↓ choose", "↑↓"], ["Enter rename", "Enter"], "A add", ["Esc back to tabs", "Esc"]] as const;
  assert.deepEqual(hintLines(hints, 60), ["↑↓ choose · Enter rename · A add · Esc back to tabs"]);
  assert.deepEqual(hintLines(hints, 45), ["↑↓ · Enter rename · A add · Esc back to tabs"]);
  assert.deepEqual(hintLines(hints, 25), ["↑↓ · Enter · A add · Esc"]);
  assert.deepEqual(hintLines(hints, 20), ["Enter · A add · Esc"]);
  assert.deepEqual(hintLines(hints, 12), ["Enter · Esc"]);
  assert.deepEqual(hintLines(hints, 2), ["Esc"]);
  assert.deepEqual(hintLines(hints, 30, 2), ["↑↓ choose · Enter rename", "A add · Esc back to tabs"]);
  assert.deepEqual(hintLines([], 30), []);
});

test("mark hints leave out marks that cannot change", () => {
  assert.deepEqual(markHints({ starred: null, reviewSoon: null }), []);
  assert.deepEqual(markHints({ starred: false, reviewSoon: true }), ["Ctrl+T star", "Ctrl+R unmark"]);
  assert.deepEqual(markHints({ starred: true, reviewSoon: null }), ["Ctrl+T unstar"]);
});

test("play hints need a voice for the workbook's language", () => {
  const workbook = { vocabularyLanguageCode: "JP" } as WorkbookRow;
  const voice = { supports: (code: string) => code === "JP" };
  assert.deepEqual(playHints(workbook, voice), [["P vocabulary · 1-5 examples · S stop", "P/1-5 play · S stop"]]);
  assert.deepEqual(playHints({ ...workbook, vocabularyLanguageCode: null }, voice), []);
  assert.deepEqual(playHints(workbook, { supports: () => false }), []);
});
