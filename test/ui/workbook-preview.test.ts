import assert from "node:assert/strict";
import { test } from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { buildKnowledge, knowledgeText, packKnowledge, workbookPreviewLayout } from "../../src/ui/display/workbook-display.js";

const cells = (wordCount: number, newCount: number, yellowCount: number, redCount: number, width: number) =>
  buildKnowledge({ wordCount, newCount, yellowCount, redCount }, width).map((part) => [part.label, part.count, part.cells]);

test("the knowledge bar fills its width and shows even the smallest tier", () => {
  assert.deepEqual(cells(1304, 1, 29, 0, 80), [["no mistakes", 1274, 77], ["1-2 mistakes", 29, 2], ["not tested yet", 1, 1]]);
  assert.deepEqual(cells(173, 67, 63, 4, 48).map(([, count]) => count), [39, 63, 4, 67]);
  for (const width of [48, 61, 80]) {
    assert.equal(cells(173, 67, 63, 4, width).reduce((total, part) => total + Number(part[2]), 0), width);
  }
  assert.deepEqual(cells(0, 0, 0, 0, 80), []);
});

test("the knowledge legend wraps when it does not fit on one line", () => {
  const parts = buildKnowledge({ wordCount: 173, newCount: 67, yellowCount: 63, redCount: 4 }, 48);
  assert.deepEqual(packKnowledge(parts, 48).map((line) => line.map(knowledgeText)), [["39 no mistakes", "63 1-2 mistakes"], ["4 3+ mistakes", "67 not tested yet"]]);
  assert.equal(packKnowledge(parts, 80).length, 1);
});

test("the preview sits beside the list only when both fit", () => {
  assert.deepEqual(workbookPreviewLayout(180, 54, 3), {
    topRows: 4, compact: false, summary: true, listWidth: 84, fullList: true, spacious: true, viewport: 3, previewWidth: 80, rows: 19,
  });
  assert.equal(workbookPreviewLayout(97, 24, 3).listWidth, 40);
  assert.equal(workbookPreviewLayout(97, 24, 3).previewWidth, 48);
  assert.equal(workbookPreviewLayout(96, 24, 3).listWidth, 0);
  assert.equal(workbookPreviewLayout(96, 24, 3).previewWidth, 80);
  assert.equal(workbookPreviewLayout(80, 14, 3).rows, 11);
});

test("the list beside the preview keeps its full look when it fits", () => {
  const list = (columns: number, rows: number, count = 3) => {
    const { fullList, listWidth, previewWidth, spacious, viewport } = workbookPreviewLayout(columns, rows, count);
    return [fullList, listWidth, previewWidth, spacious, viewport];
  };
  assert.deepEqual(list(116, 24), [false, 40, 67, false, 16]);
  assert.deepEqual(list(117, 24), [true, 48, 60, true, 3]);
  assert.deepEqual(list(140, 24), [true, 51, 80, true, 3]);
  assert.deepEqual(list(180, 24, 7), [true, 84, 80, false, 8]);
  assert.deepEqual(list(180, 24, 40), [true, 84, 80, false, 8]);
  assert.deepEqual(list(180, 19), [false, 40, 80, false, 13]);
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
