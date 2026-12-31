import assert from "node:assert/strict";
import test from "node:test";
import type { ImportFieldChange } from "../../src/domain/import-plan.js";
import { savedWordNote } from "../../src/domain/saved-words.js";
import type { ImportPreviewRow } from "../../src/state/import-preview.js";
import { fitImportRows, importDetailRows, importRowColors, importRowStatus, importScreenLayout, importTextRows, type ImportDetailRow } from "../../src/ui/display/import-display.js";
import { displayWidth } from "../../src/ui/text-layout.js";
import { DIFF_ADDED_COLOR, DIFF_ADDED_WORD_COLOR, DIFF_CHANGED_COLOR, DIFF_REMOVED_COLOR } from "../../src/ui/theme.js";

const row = (changes: ImportFieldChange[], extra: Partial<ImportPreviewRow> = {}): ImportPreviewRow => ({
  record: { recordNumber: 1, line: 1, vocabulary: "word", issues: [] }, status: "changed", excluded: false, changes, ...extra,
});
const value = (label: string, before: string, after: string): ImportFieldChange => ({ label, kind: "value", before, after, cleared: after ? [] : [before] });

const textOf = (row: ImportDetailRow) => row.spans.map((span) => span.text).join("");
const texts = (rows: ImportDetailRow[]) => rows.map((row) => textOf(row).trimEnd());

test("details show changes as a diff, with cleared data first", () => {
  const changes = [value("English", "", "new"), value("Note", "rule", "entirely different"), value("Chinese", "跑", ""),
    { label: "Type", kind: "tag" as const, before: "noun, verb", after: "verb", cleared: ["noun"] }];
  const rows = importDetailRows(row(changes, { repeatsLine: 4 }), 60);
  assert.deepEqual(texts(rows), [
    "Clears 1 value and 1 tag", "  Chinese   - 跑", "",
    "  Type      - noun, verb", "            + verb", "",
    "Repeats the word on line 4. The later record wins.", "",
    "Replaces 1 value, adds 1 value", "  English   + new", "",
    "  Note      - rule", "            + entirely different",
  ]);
  const diff = rows.filter((line) => line.spans.some((span) => span.background));
  assert.ok(diff.every((line) => displayWidth(textOf(line)) === 60), "Diff lines fill the width");
  assert.equal(rows[1].spans.at(-1)!.background, DIFF_REMOVED_COLOR);
  assert.equal(rows[4].spans.at(-1)!.background, DIFF_ADDED_COLOR);
  assert.deepEqual(texts(importDetailRows(row([value("English", "", "new")], { status: "new" }), 60)), ["Adds a new word with 1 value", "  English   + new"]);
  assert.deepEqual(texts(importDetailRows(row([], { status: "unchanged" }), 60)), ["Nothing changes."]);
});

test("details highlight changed words and wrap long values without losing text", () => {
  const before = `${"漢字とかな、".repeat(12)}end`;
  const rows = importDetailRows(row([value("Note", before, `${before} added`)]), 50);
  assert.ok(rows.every((line) => displayWidth(textOf(line)) <= 50));
  const added = rows.slice(rows.findIndex((line) => textOf(line).includes(" + ")));
  assert.equal(added.map((line) => line.spans.slice(2, -1).map((span) => span.text).join("")).join("").replaceAll(" ", ""), `${before}added`);
  assert.ok(added.every((line) => !/^[、。]/.test(line.spans[2].text)));
  assert.match(rows.flatMap((line) => line.spans).filter((span) => span.background === DIFF_ADDED_WORD_COLOR).map((span) => span.text).join(""), /^\s?added$/);
  assert.deepEqual(texts(importTextRows([{ text: "one two three", color: "red" }], 8)), ["one two", "three"]);
});

test("row colors show what importing a record writes", () => {
  const background = (extra: Partial<ImportPreviewRow>, changes: ImportFieldChange[] = []) => importRowColors(row(changes, extra)).background;
  assert.equal(background({ status: "new" }), DIFF_ADDED_COLOR);
  assert.equal(background({}, [value("A", "x", "y")]), DIFF_CHANGED_COLOR);
  assert.equal(background({}, [value("A", "x", "")]), DIFF_REMOVED_COLOR);
  for (const extra of [{ status: "unchanged" }, { status: "skipped" }, { status: "new", excluded: true }] as const) assert.equal(background(extra), undefined);
});

test("row status flags cleared data, problems, and records left out", () => {
  const issues = [{ line: 1, kind: "ignored-tag" as const, message: "unknown" }];
  const record = { recordNumber: 1, line: 1, vocabulary: "word", issues };
  assert.equal(importRowStatus(row([value("A", "x", "y")])).text, "Changed");
  assert.equal(importRowStatus(row([value("A", "x", "")], { record })).text, "Changed, clears !");
  assert.equal(importRowStatus(row([], { status: "new", excluded: true })).text, "Left out");
  assert.equal(importRowStatus(row([], { status: "skipped", record })).text, "Skipped !");
});

test("details give up gaps before content", () => {
  const rows: ImportDetailRow[] = ["a", "b", "", "c", "d"].map((text) => text ? { spans: [{ text }] } : { spans: [], gap: true });
  assert.deepEqual(texts(fitImportRows(rows, 5)), ["a", "b", "", "c", "d"]);
  assert.deepEqual(texts(fitImportRows(rows, 4)), ["a", "b", "c", "d"]);
  assert.deepEqual(texts(fitImportRows(rows, 3)), ["a", "b", "2 more lines. Press Enter to see all."]);
  assert.deepEqual(texts(fitImportRows(rows, 1)), ["a"]);
});

test("the import screen stays below the terminal height", () => {
  for (const width of [80, 109, 110, 178]) for (const options of [2, 3]) for (const records of [1, 3, 100]) {
    for (let rows = 14; rows <= 60; rows++) {
      const layout = importScreenLayout(rows, width, options, records);
      const { sideBySide, spacious, listRows, detailRows } = layout;
      assert.equal(sideBySide, width >= 110);
      const body = sideBySide ? Math.max(listRows + 2, detailRows) : listRows + 2 + detailRows + (spacious ? 1 : 0);
      assert.ok(4 + options + (spacious ? 3 : 0) + body < rows, JSON.stringify({ rows, width, ...layout }));
      assert.ok(listRows >= Math.min(3, records) && detailRows >= 1);
      if (sideBySide) assert.equal(layout.listWidth + 4 + layout.detailWidth, width);
    }
  }
});

test("a word of another workbook shows where it is saved", () => {
  const elsewhere = [{ entryId: 1, workbookId: 2, workbookName: "Japanese N5", vocabulary: "会議", kana: "かいぎ", meaning: "meeting" }];
  const leftOut = row([], { status: "new", excluded: true, elsewhere });
  assert.equal(importRowStatus(leftOut).text, "In Japanese N5");
  assert.deepEqual(texts(importDetailRows(leftOut, 60)).slice(0, 2), ["Already in Japanese N5: かいぎ, meeting.", "Left out of this import. Press Space to include it."]);
  assert.equal(importRowStatus({ ...leftOut, excluded: false }).text, "New !");
  const others = [{ ...elsewhere[0], meaning: "" }, { ...elsewhere[0], kana: "", meaning: "council" }, { ...elsewhere[0], workbookId: 3, workbookName: "Travel", kana: "", meaning: "" }];
  assert.equal(savedWordNote(others), "Already in Japanese N5: かいぎ; council and in Travel");
});
