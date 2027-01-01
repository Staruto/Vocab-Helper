import assert from "node:assert/strict";
import test from "node:test";
import { defaultSetup, WORKBOOK_LANGUAGES } from "../../src/domain/workbook-setup.js";
import { namesText, newWorkbookLayout, setupParts } from "../../src/ui/display/new-workbook-display.js";

test("the preview sits beside the question only on wide terminals", () => {
  const { left, listWidth, dividerWidth, previewWidth, listRows } = newWorkbookLayout(120, 30);
  assert.deepEqual([left, listWidth, dividerWidth, previewWidth, listRows], [2, 58, 5, 53, 13]);
  assert.equal(newWorkbookLayout(183, 54).previewWidth, 66);
  assert.equal(newWorkbookLayout(183, 54).listRows, 18);
  assert.deepEqual([newWorkbookLayout(109, 30).previewWidth, newWorkbookLayout(109, 30).listWidth], [0, 62]);
  assert.equal(newWorkbookLayout(40, 24).listWidth, 36);
  assert.deepEqual([newWorkbookLayout(80, 24).showTrail, newWorkbookLayout(75, 24).showTrail], [true, false]);
});

test("every page of a new workbook fits the terminal", () => {
  for (let rows = 14; rows <= 60; rows++) {
    const layout = newWorkbookLayout(120, rows);
    const used = layout.topRows + (layout.compact ? 2 : 3) + layout.gapRows + layout.rows + 2;
    assert.ok(used < rows && layout.listRows >= 6, `${rows}: ${used} rows, ${layout.listRows} in the list`);
  }
});

test("names that do not fit are counted", () => {
  const names = ["English", "日本語訳", "Chinese"];
  assert.equal(namesText(names, 26), "English, 日本語訳, Chinese");
  assert.equal(namesText(names, 25), "English, 日本語訳, +1");
  assert.equal(namesText(names, 5), "Engl…");
  assert.equal(namesText([], 20), "None");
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
