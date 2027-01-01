import assert from "node:assert/strict";
import { test } from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";

test("coming reviews count the words of each day after today, and only in their workbook", () => {
  const repository = new VocabularyRepository(":memory:");
  try {
    const { id } = repository.createWorkbook("Words");
    const other = repository.createWorkbook("Other");
    const [right, alsoRight, wrong] = ["a", "b", "c", "never tested"].map((word) => repository.addEntry(id, word, "meaning").id);
    const elsewhere = repository.addEntry(other.id, "e", "meaning").id;
    repository.completePracticeSession(id, [{ entryId: right, answers: [true] }, { entryId: alsoRight, answers: [true] }, { entryId: wrong, answers: [false, true] }], "2026-12-20");
    repository.completePracticeSession(other.id, [{ entryId: elsewhere, answers: [false, true] }], "2026-12-20");
    // One mistake comes back after 7 days, and a right answer after 15.
    assert.deepEqual(repository.listComingReviews(id, "2026-12-25", 11), [0, 1, 0, 0, 0, 0, 0, 0, 0, 2, 0]);
    assert.deepEqual(repository.listComingReviews(id, "2026-12-25", 9), [0, 1, 0, 0, 0, 0, 0, 0, 0]);
    assert.deepEqual(repository.listComingReviews(id, "2026-12-27", 3), [0, 0, 0]); // Due today is not coming any more.
    assert.deepEqual(repository.listComingReviews(other.id, "2026-12-26", 2), [1, 0]);
  } finally { repository.close(); }
});

test("starred words are counted only while they have no mistakes", () => {
  const repository = new VocabularyRepository(":memory:");
  const count = (): number => repository.listWorkbooks()[0].starredCount;
  try {
    const { id } = repository.createWorkbook("Words");
    const entryId = repository.addEntry(id, "a", "meaning").id;
    repository.completePracticeSession(id, [{ entryId, answers: [true] }], "2026-12-20");
    assert.equal(count(), 0);
    repository.setStarred(entryId, true);
    assert.equal(count(), 1);
    repository.completePracticeSession(id, [{ entryId, answers: [false, true] }], "2026-12-21");
    assert.equal(count(), 0);
  } finally { repository.close(); }
});
