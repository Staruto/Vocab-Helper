import assert from "node:assert/strict";
import test from "node:test";
import { STARRED_COLOR, tierColor } from "../../src/ui/theme.js";

test("starred words have their own green", () => {
  assert.equal(tierColor({ tier: "green", starred: true }), STARRED_COLOR);
  assert.equal(tierColor({ tier: "green", starred: false }), "green");
  assert.notEqual(STARRED_COLOR, "green");
});
