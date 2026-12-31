import assert from "node:assert/strict";
import test from "node:test";
import { DOWN, ENTER, UP, withTui } from "../support/tui.js";

const CTRL_P = "\x10"; const CTRL_S = "\x13";

test("a word of another workbook is announced before it is saved", { timeout: 60_000 }, () => withTui(30, (repository) => {
  repository.addEntry(repository.createWorkbook("Japanese N4", "Word", "JP").id, "駅", "station");
  repository.addEntry(repository.createWorkbook("Japanese N5", "Word", "JP").id, "会議", "meeting");
}, async ({ key }) => {
  await key(ENTER, /Page 1\/1/);
  await key("/add", /\/add/);
  await key(ENTER, /New Vocabulary/);
  await key("会議", /Already in Japanese N5: meeting/);
  assert.doesNotMatch(await key("室", /会議室/), /Already in/);
  await key("\x7f", /Already in Japanese N5/);
  assert.match(await key(CTRL_S, /Unsaved vocabulary changes/), /Already in Japanese N5: meeting[\s\S]*> Continue Editing/);
  await key(UP, /> Discard Changes/);
  await key(ENTER, /Page 1\/1/);
  await key("/import", /import/);
  await key(ENTER, /No records yet/);
  await key("Word: 会議\r\rWord: 電車", /2 records: 1 new, 1 in another workbook/);
  assert.match(await key(CTRL_P, /All 2/), /会議 .*In Japanese N5[\s\S]*Leaves out 1 word that another workbook has/);
  await key(DOWN, /Already in Japanese N5: meeting\.\s+Left out of this import/);
  assert.match(await key(" ", /\[x\] 会議/), /New !/);
  await key(UP, /adds 2 words/);
  await key(DOWN, /Already in Japanese N5/);
  await key(" ", /\[ \] 会議/);
  await key(CTRL_S, /Added 1, updated 0/);
}, 100));
