import assert from "node:assert/strict";
import test from "node:test";
import type { EntryRow, MetadataAttribute } from "../../src/data/db.js";
import { buildTableLayout } from "../../src/ui/components/vocabulary-table.js";
import { LIST_ORDER_ROWS, vocabularyScreenLayout } from "../../src/ui/display/vocabulary-layout.js";

function screenRows(rows: number, panel: "status" | "palette" | "listOrder", messageRows = 1): number {
  const layout = vocabularyScreenLayout(rows, panel, messageRows);
  const panelRows = panel === "palette" ? layout.suggestionRows : panel === "listOrder" ? LIST_ORDER_ROWS : 0;
  return 12 + (layout.messageReplacesHints ? messageRows - 1 : messageRows) + layout.tableRows + panelRows;
}

test("the workbook page stays below the terminal height with every panel", () => {
  for (let rows = 14; rows <= 60; rows++) {
    assert.ok(screenRows(rows, "status") < rows, `status at ${rows}`);
    assert.ok(screenRows(rows, "palette") < rows, `palette at ${rows}`);
    if (rows >= 18) assert.ok(screenRows(rows, "listOrder") < rows, `list order at ${rows}`);
    if (rows >= 18) assert.ok(screenRows(rows, "status", 4) < rows, `long message at ${rows}`);
  }
  assert.equal(vocabularyScreenLayout(40, "palette").tableRows, 20);
});

test("page size follows terminal height without depending on the open panel", () => {
  assert.equal(vocabularyScreenLayout(50).pageSize, 20);
  assert.equal(vocabularyScreenLayout(40).pageSize, 20);
  assert.equal(vocabularyScreenLayout(30).pageSize, 16);
  assert.equal(vocabularyScreenLayout(24).pageSize, 10);
  for (let rows = 5; rows <= 60; rows++) {
    const { pageSize } = vocabularyScreenLayout(rows);
    assert.ok(pageSize >= 1);
    assert.equal(vocabularyScreenLayout(rows, "palette").pageSize, pageSize);
    assert.equal(vocabularyScreenLayout(rows, "listOrder").pageSize, pageSize);
  }
});

const attribute = (key: string, visible = true): MetadataAttribute => ({ key, role: key === "vocab" ? "vocabulary" : "optional", label: key, languageCode: null, required: false, visible, displayOrder: 0 });

test("columns are equally wide, fill the terminal, and stay in place for any shown fields", () => {
  const entries = [{ id: 7, tags: [] }, { id: 2161, tags: [] }] as unknown as EntryRow[];
  for (const width of [80, 120, 178]) {
    for (let count = 1; count <= 5; count++) {
      const attributes = [attribute("vocab"), ...Array.from({ length: count - 1 }, (_, index) => attribute(`field${index}`)), attribute("hidden", false)];
      const { idWidth, columns } = buildTableLayout(entries, attributes, [], width);
      assert.equal(idWidth, 7);
      assert.equal(columns.length, count);
      assert.equal(idWidth + columns.reduce((total, column) => total + column.width, 0) + count + 2, width);
      const [first, ...others] = [idWidth + columns[0].width, ...columns.slice(1).map((column) => column.width)];
      if (width >= 120) assert.ok(others.every((other) => Math.abs(other - first) <= count), `${width}: ${[first, ...others]}`);
    }
  }
});
