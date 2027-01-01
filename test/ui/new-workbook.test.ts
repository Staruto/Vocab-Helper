import assert from "node:assert/strict";
import test from "node:test";
import { defaultSetup, WORKBOOK_LANGUAGES } from "../../src/domain/workbook-setup.js";
import { newWorkbookLayout, setupParts } from "../../src/ui/display/new-workbook-display.js";

test("the preview sits beside the form only on wide terminals", () => {
  const { formWidth, previewWidth, dividerWidth, rows } = newWorkbookLayout(120, 30, 13);
  assert.deepEqual([formWidth, dividerWidth, previewWidth, rows], [54, 5, 57, 17]);
  assert.equal(newWorkbookLayout(183, 54, 13).previewWidth, 66);
  assert.equal(newWorkbookLayout(109, 30, 13).previewWidth, 0);
  assert.equal(newWorkbookLayout(80, 24, 13).formWidth, 72);
  assert.equal(newWorkbookLayout(40, 24, 13).formWidth, 36);
  assert.ok(newWorkbookLayout(120, 14, 11).rows <= 11);
  assert.equal(newWorkbookLayout(120, 14, 11).compact, true);
});

test("the preview joins numbered fields, and counts what does not fit", () => {
  const japanese = defaultSetup(WORKBOOK_LANGUAGES[0]);
  const names = (rows: number) => setupParts(japanese, rows).map(({ name }) => name);
  assert.deepEqual(names(20), ["Japanese", "English", "読み方 (kana)", "Example Sentence 1-5", "Common Collocations", "Similar Words", "Verb Pair", "Part of Speech"]);
  assert.deepEqual(names(4), ["Japanese", "English", "読み方 (kana)", "and 5 more"]);
  const inactive = { ...japanese, attributes: { ...japanese.attributes, fields: japanese.attributes.fields.map((field) => field.presetKey === "example_sentence_3" ? { ...field, active: false } : field) } };
  const joined = setupParts(inactive, 20).map(({ name }) => name);
  assert.ok(joined.includes("Example Sentence 1-2") && joined.includes("Example Sentence 4-5"), joined.join());
});
