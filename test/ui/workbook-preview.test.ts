import assert from "node:assert/strict";
import { test } from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { buildKnowledge, knowledgeText, packKnowledge, workbookPreviewLayout } from "../../src/ui/display/workbook-display.js";

const cells = (wordCount: number, newCount: number, yellowCount: number, redCount: number, width: number, starredCount = 0) =>
  buildKnowledge({ wordCount, newCount, yellowCount, redCount, starredCount }, width).map((part) => [part.label, part.count, part.cells]);

test("the knowledge bar fills its width and shows even the smallest tier", () => {
  assert.deepEqual(cells(1304, 1, 29, 0, 80), [["no mistakes", 1274, 77], ["1-2 mistakes", 29, 2], ["not tested yet", 1, 1]]);
  assert.deepEqual(cells(173, 67, 63, 4, 48).map(([, count]) => count), [39, 63, 4, 67]);
  for (const width of [48, 61, 80]) {
    assert.equal(cells(173, 67, 63, 4, width).reduce((total, part) => total + Number(part[2]), 0), width);
  }
  assert.deepEqual(cells(0, 0, 0, 0, 80), []);
  // Starred words come first, and are no longer a part of "no mistakes".
  assert.deepEqual(cells(768, 0, 116, 6, 109, 38), [["starred", 38, 5], ["no mistakes", 608, 87], ["1-2 mistakes", 116, 16], ["3+ mistakes", 6, 1]]);
});

test("the knowledge legend wraps when it does not fit on one line", () => {
  const parts = buildKnowledge({ wordCount: 173, newCount: 67, yellowCount: 63, redCount: 4, starredCount: 0 }, 48);
  assert.deepEqual(packKnowledge(parts, 48).map((line) => line.map(knowledgeText)), [["39 no mistakes", "63 1-2 mistakes"], ["4 3+ mistakes", "67 not tested yet"]]);
  assert.equal(packKnowledge(parts, 80).length, 1);
});

test("the preview sits beside a short list only when both fit", () => {
  assert.deepEqual(workbookPreviewLayout(183, 54, 3), {
    topRows: 4, compact: false, summary: true, listWidth: 44, spacious: true, viewport: 3, previewWidth: 109, rows: 18,
  });
  const widths = (columns: number) => { const { listWidth, previewWidth } = workbookPreviewLayout(columns, 24, 3); return [listWidth, previewWidth]; };
  assert.deepEqual(widths(120), [44, 67]);
  assert.deepEqual(widths(101), [44, 48]);
  assert.deepEqual(widths(100), [0, 96]);
  assert.equal(workbookPreviewLayout(80, 14, 3).rows, 11);
});

test("the list beside the preview scrolls when it has too many workbooks", () => {
  const list = (rows: number, count: number) => { const { spacious, viewport } = workbookPreviewLayout(120, rows, count); return [spacious, viewport]; };
  assert.deepEqual(list(24, 5), [true, 5]);
  assert.deepEqual(list(24, 7), [false, 7]);
  assert.deepEqual(list(24, 40), [false, 7]);
  assert.deepEqual(list(19, 40), [false, 13]); // One row per workbook.
});

test("the menu counts tested words with mistakes by tier", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    const { id } = repository.createWorkbook("Words");
    const [first, second, third] = ["a", "b", "c", "d"].map((word) => repository.addEntry(id, word, "meaning"));
    repository.completePracticeSession(id, [
      { entryId: first.id, answers: [true] }, { entryId: second.id, answers: [false, true] }, { entryId: third.id, answers: [false, false, false, true] },
    ], "2026-01-01");
    const [{ newCount, yellowCount, redCount }] = repository.listWorkbooks();
    assert.deepEqual([newCount, yellowCount, redCount], [1, 1, 1]);
  } finally { repository.close(); }
});
