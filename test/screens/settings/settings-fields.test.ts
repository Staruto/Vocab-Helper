import assert from "node:assert/strict";
import test from "node:test";
import { stripVTControlCharacters as plain } from "node:util";
import { createPresetAttributes } from "../../../src/domain/attributes.js";
import { app, selectedTab, down, esc, right } from "../../support/settings-app.js";

test("/tag opens the Tags section, where tags can be added, renamed and removed", { timeout: 30_000 }, async () => {
  const a = await app(80);
  try {
    await a.frame(/> Settings keyboard test/); await a.press("\r", /Page 1\/1/);
    await a.press("/tag", /\/tag/);
    selectedTab(await a.press("\r", /> +Topic/), "Tags", false);
    await a.press("a", /New tag in Topic/); await a.press("tag 00", /> +tag 00/);
    await a.press("\r", /Tag names in Topic must be unique/);
    await a.press("\x15"); await a.press("Extra", /> +Extra/); await a.press("\r", /21 tags/);
    await a.press("\r", /type a new name/); await a.press("s", /> Topics +● shown/); await a.press("\r", /Topics: shown as/);
    await a.press(down, /> +Tag 00/); await a.press(down, /> +Tag 01/);
    await a.press("d", /Delete Tag 01\? No words use it/);
    await a.press("y", /Tag 01 will be deleted when you save/);
    await a.leave(/Unsaved settings changes/); await a.press("\r", /Page 1\/1/);
    a.read((r) => {
      const [type] = r.listTagTypes(a.workbook.id);
      const names = type.tags.map(({ name }) => name);
      assert.equal(type.name, "Topics"); assert.equal(names.length, 20);
      assert.ok(names.includes("Extra") && !names.includes("Tag 01"));
      assert.equal(r.getEntry(a.entry.id)?.tags.length, 1);
    });
  } finally { await a.close(); }
});

test("an inactive preset shows no list column until it is activated", { timeout: 30_000 }, async () => {
  const a = await app(100);
  try {
    a.read((r) => {
      const workbook = r.createConfiguredWorkbook({
        name: "Preset test", vocabularyKind: "preset_language", vocabularyLabel: "Japanese", vocabularyLanguageCode: "JP",
        meaningAttributes: [{ position: 1, label: "Meaning", languageCode: null }], presetAttributes: createPresetAttributes("JP"), optionalAttributes: [], tagTypes: [],
      });
      r.setCurrentWorkbookId(workbook.id);
    });
    await a.restart();
    await a.frame(/> Preset test/); await a.press("\r", /Page 1\/1/);
    await a.press("/setting", /\/setting/); await a.press("\r", /General +Attributes/); await a.press(right, /Fields that every word/);
    for (let i = 0; i < 5; i++) await a.press(down);
    await a.frame(/> Example Sentence 1 +○ hidden/);
    const inactive = plain(await a.press("i", /Example Sentence 1: inactive\. Its text is kept, and comes back when you activate it\./));
    assert.match(inactive, /> Example Sentence 1 +- +inactive/);
    assert.match(inactive, /↑↓ choose · I activate ·/);
    await a.press(" ", /Press I to activate this attribute/);
    await a.press("i", /> Example Sentence 1 +○ hidden/);
    await a.leave(/Page 1\/1/); // Reverting leaves nothing to save.
  } finally { await a.close(); }
});

test("combined removal confirmation covers fields and tag assignments and can be cancelled", { timeout: 30_000 }, async () => {
  const a = await app(80);
  try {
    await a.open(); await a.press(right, /Fields that every word/); await a.press(down); await a.press(down); await a.press(down); await a.press(down, /> +Note/);
    await a.press("\x1b[3~", /Delete Note\?/); await a.press("y", /Note will be deleted/);
    await a.press(esc, /←→ tabs/); await a.press(right, /Organize tags/); await a.press(down, /> +Topic/);
    await a.press("d", /Delete Topic and its 20 tags\? 1 word will lose these tags/); await a.press("y", /Topic will be deleted/);
    await a.leave(/Unsaved settings changes/);
    let rendered = await a.press("\r", /Confirm data removal/);
    assert.match(plain(rendered), /Note: 1 populated value/);
    assert.match(plain(rendered), /Topic: 1 assignment/);
    a.read((r) => { assert.equal(r.getEntry(a.entry.id)?.attributes.note, "stored note"); assert.equal(r.getEntry(a.entry.id)?.tags.length, 1); });
    await a.press(esc, /Settings - /);
    await a.leave(/Unsaved settings changes/); await a.press("\r", /Confirm data removal/);
    await a.press("\r", /Type yes to confirm/);
    await a.press("yes"); await a.press("\r", /Page 1\/1/);
    a.read((r) => { assert.equal(r.getEntry(a.entry.id)?.attributes.note, undefined); assert.deepEqual(r.getEntry(a.entry.id)?.tags, []); });
  } finally { await a.close(); }
});
