import assert from "node:assert/strict";
import test from "node:test";
import type { EntryRow, WorkbookRow } from "../../src/data/db.js";
import { otherMatchesNote } from "../../src/ui/display/search-display.js";

const workbooks = ["N5", "N3", "N2"].map((name, index) => ({ id: index + 2, name }) as WorkbookRow);
const words = (...workbookIds: number[]) => workbookIds.map((workbookId) => ({ workbookId }) as EntryRow);
const note = (own: EntryRow[], others: EntryRow[], searchOthers = false, otherWorkbooks = workbooks.slice(0, 1), query = "とし") => otherMatchesNote({ query, own, others, otherWorkbooks, searchOthers });

test("a search says what the other workbooks have", () => {
  assert.equal(note(words(1, 1), words(2, 2, 2)), "3 more matches in N5");
  assert.equal(note([], words(2)), "1 match in N5");
  assert.equal(note(words(1), words(2, 4), false, workbooks), "2 more matches in N5 and N2");
  assert.equal(note(words(1), words(2, 3, 4), false, workbooks), "3 more matches in 3 other workbooks");
  assert.equal(note([], []), "No match in N5 either");
  assert.equal(note(words(1), []), "");
  assert.equal(note([], [], false, []), "");
});

test("a search of all workbooks says where its matches are", () => {
  assert.equal(note(words(1, 1), words(2), true), "2 in this workbook, 1 in N5");
  assert.equal(note([], words(2), true), "None in this workbook, 1 in N5");
  assert.equal(note(words(1), [], true, workbooks), "1 in this workbook, none in 3 other workbooks");
  assert.equal(note(words(1), [], true, undefined, ""), "Also searches N5");
  assert.equal(note(words(1), [], false, undefined, ""), "");
});
