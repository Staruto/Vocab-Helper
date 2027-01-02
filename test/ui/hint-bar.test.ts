import assert from "node:assert/strict";
import test from "node:test";
import type { EntryRow, WorkbookRow } from "../../src/data/db.js";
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
  assert.deepEqual(markHints({ starred: null, reviewSoon: false }), [["Ctrl+R review soon", "Ctrl+R soon"]]);
  assert.deepEqual(markHints({ starred: null, reviewSoon: false, isNew: true }), [["Ctrl+R learn first", "Ctrl+R first"]]);
});

test("play hints need a voice for the workbook's language, and name the examples that exist", () => {
  const metadataAttributes = [1, 2, 3, 4, 5].map((number) => ({ key: `ex_${number}`, presetKey: `example_sentence_${number}`, role: "optional" }));
  const workbook = { vocabularyLanguageCode: "JP", metadataAttributes } as WorkbookRow;
  const voice = { supports: (code: string) => code === "JP" };
  const entry = (...filled: number[]) => ({ vocabulary: "猫", attributes: Object.fromEntries(filled.map((number) => [`ex_${number}`, "猫がいる。"])) }) as unknown as EntryRow;
  assert.deepEqual(playHints(workbook, entry(1, 2, 3, 4, 5), voice), [["P vocabulary · 1-5 examples · S stop", "P/1-5 play · S stop"]]);
  assert.deepEqual(playHints(workbook, entry(1), voice), [["P vocabulary · 1 example · S stop", "P/1 play · S stop"]]);
  assert.deepEqual(playHints(workbook, entry(1, 3), voice), [["P vocabulary · 1,3 examples · S stop", "P/1,3 play · S stop"]]);
  assert.deepEqual(playHints(workbook, entry(), voice), [["P vocabulary · S stop", "P play · S stop"]]);
  assert.deepEqual(playHints({ ...workbook, vocabularyLanguageCode: null }, entry(1), voice), []);
  assert.deepEqual(playHints(workbook, entry(1), { supports: () => false }), []);
});
