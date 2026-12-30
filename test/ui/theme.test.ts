import assert from "node:assert/strict";
import test from "node:test";
import { AUXILIARY_TEXT_COLOR, DANGER_COLOR, selectedRowTextColor, STARRED_COLOR, tierColor, YELLOW_TIER_COLOR } from "../../src/ui/theme.js";

test("starred words have their own green", () => {
  assert.equal(tierColor({ tier: "green", starred: true }), STARRED_COLOR);
  assert.equal(tierColor({ tier: "green", starred: false }), "green");
  assert.notEqual(STARRED_COLOR, "green");
});

test("a selected row lightens only the colors that are hard to read on its background", () => {
  assert.equal(selectedRowTextColor(YELLOW_TIER_COLOR), YELLOW_TIER_COLOR);
  assert.equal(selectedRowTextColor(tierColor({ tier: "red", starred: false })), DANGER_COLOR);
  assert.notEqual(selectedRowTextColor(AUXILIARY_TEXT_COLOR), AUXILIARY_TEXT_COLOR);
  assert.equal(selectedRowTextColor(undefined), undefined);
});
