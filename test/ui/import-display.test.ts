import assert from "node:assert/strict";
import test from "node:test";
import type { ImportFieldChange } from "../../src/domain/import-plan.js";
import type { ImportPreviewRow } from "../../src/state/import-preview.js";
import { fitImportLines, importDetailLines, importRowStatus, importScreenLayout, wrapImportLine } from "../../src/ui/display/import-display.js";
import { displayWidth } from "../../src/ui/text-layout.js";

const row = (changes: ImportFieldChange[], extra: Partial<ImportPreviewRow> = {}): ImportPreviewRow => ({
  record: { recordNumber: 1, line: 1, vocabulary: "word", issues: [] }, status: "changed", excluded: false, changes, ...extra,
});
const value = (label: string, before: string, after: string): ImportFieldChange => ({ label, kind: "value", before, after, cleared: after ? [] : [before] });

test("details list cleared data first and always show both sides of a long change", () => {
  const changes = [value("English", "", "new"), value("Note", "漢字".repeat(40), "b".repeat(200)), value("Chinese", "跑", ""),
    { label: "Type", kind: "tag" as const, before: "noun, verb", after: "verb", cleared: ["noun"] }];
  const lines = importDetailLines(row(changes, { repeatsLine: 4 }), 60);
  assert.deepEqual(lines.map((line) => line.text.split(":")[0]), ["Chinese", "Type", "Repeats the word on line 4. The later record wins.", "English", "Note"]);
  assert.equal(lines[0].text, "Chinese: 跑 → cleared");
  assert.equal(lines[1].text, "Type: noun, verb → verb (removes noun)");
  assert.equal(lines[3].text, "English: (empty) → new");
  assert.match(lines[4].text, /漢.*→ bbb/);
  assert.ok(lines.every((line) => displayWidth(line.text) <= 60));
  assert.ok(importDetailLines(row(changes), Infinity).at(-1)!.text.endsWith("b".repeat(200)));
});

test("row status flags cleared data, problems, and records left out", () => {
  const issues = [{ line: 1, kind: "ignored-tag" as const, message: "unknown" }];
  const record = { recordNumber: 1, line: 1, vocabulary: "word", issues };
  assert.equal(importRowStatus(row([value("A", "x", "y")])).text, "Changed");
  assert.equal(importRowStatus(row([value("A", "x", "")], { record })).text, "Changed, clears !");
  assert.equal(importRowStatus(row([], { status: "new", excluded: true })).text, "Left out");
  assert.equal(importRowStatus(row([], { status: "skipped", record })).text, "Skipped !");
});

test("detail lines fit their area and wrap without losing text", () => {
  const lines = ["a", "b", "c", "d"].map((text) => ({ text }));
  assert.deepEqual(fitImportLines(lines, 4), lines);
  assert.deepEqual(fitImportLines(lines, 3).map((line) => line.text), ["a", "b", "2 more. Press Enter to see all."]);
  const wrapped = wrapImportLine({ text: "漢字かなabc", color: "red" }, 5);
  assert.equal(wrapped.map((line) => line.text).join(""), "漢字かなabc");
  assert.ok(wrapped.every((line) => displayWidth(line.text) <= 5 && line.color === "red"));
});

test("the import screen stays below the terminal height", () => {
  for (let rows = 14; rows <= 60; rows++) {
    const { listRows, detailRows } = importScreenLayout(rows);
    assert.ok(listRows >= 3);
    assert.equal(detailRows === 1, rows < 20);
    assert.ok(9 + listRows + detailRows < rows);
  }
});
