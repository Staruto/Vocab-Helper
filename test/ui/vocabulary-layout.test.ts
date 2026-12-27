import assert from "node:assert/strict";
import test from "node:test";
import { vocabularyScreenLayout } from "../../src/ui/display/vocabulary-layout.js";

function screenRows(rows: number, panel: "status" | "palette" | "listOrder"): number {
  const layout = vocabularyScreenLayout(rows, panel);
  const spacers = layout.spaciousPanel ? (panel === "palette" ? 1 : 3) : 0;
  const panelRows = panel === "status" ? layout.statusRows : (panel === "palette" ? layout.suggestionRows : 6) + spacers;
  return 11 + (layout.showProgress ? 3 : 0) + layout.tableRows + panelRows;
}

test("the workbook page stays below the terminal height with every panel", () => {
  for (let rows = 14; rows <= 60; rows++) {
    assert.ok(screenRows(rows, "status") < rows, `status at ${rows}`);
    assert.ok(screenRows(rows, "palette") < rows, `palette at ${rows}`);
    if (rows >= 18) assert.ok(screenRows(rows, "listOrder") < rows, `list order at ${rows}`);
  }
});

test("page size follows terminal height without depending on the open panel", () => {
  assert.equal(vocabularyScreenLayout(50).pageSize, 20);
  assert.equal(vocabularyScreenLayout(40).pageSize, 20);
  assert.equal(vocabularyScreenLayout(30).pageSize, 14);
  assert.equal(vocabularyScreenLayout(24).pageSize, 8);
  for (let rows = 5; rows <= 60; rows++) {
    const { pageSize } = vocabularyScreenLayout(rows);
    assert.ok(pageSize >= 1);
    assert.equal(vocabularyScreenLayout(rows, "palette").pageSize, pageSize);
    assert.equal(vocabularyScreenLayout(rows, "listOrder").pageSize, pageSize);
  }
});
