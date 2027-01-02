import assert from "node:assert/strict";
import test from "node:test";
import { stripVTControlCharacters as plain } from "node:util";
import { settingsTabWindow } from "../../../src/ui/screens/settings/settings-navigation.js";
import { app, selectedTab, down, left, right, up } from "../../support/settings-app.js";

test("settings row shows all sections whenever their labels fit", () => {
  const allChanged = Array.from({ length: 7 }, () => true);
  for (let selected = 0; selected < 7; selected++) {
    assert.deepEqual(settingsTabWindow(64, selected), [0, 1, 2, 3, 4, 5, 6]);
    assert.deepEqual(settingsTabWindow(71, selected, allChanged), [0, 1, 2, 3, 4, 5, 6]);
    assert.ok(settingsTabWindow(70, selected, allChanged).length < 7);
    assert.ok(settingsTabWindow(40, selected, allChanged).includes(selected));
  }
});

test("settings tabs retain drafts, validate together and save all sections", { timeout: 60_000 }, async () => {
  const a = await app(80);
  try {
    let rendered = await a.open();
    assert.match(plain(rendered), /Settings - Settings keyboard test[^\n]*\n General +Attributes +Tags +Import +Test +Appearance +TTS *\n─+/);
    assert.match(plain(rendered), /Daily goal +No goal/);
    assert.doesNotMatch(plain(rendered), /> Daily goal/);
    selectedTab(rendered, "General", true);
    rendered = await a.press(left, /Text-to-speech/);
    selectedTab(rendered, "TTS", true);
    await a.press(right, /Daily goal/);
    rendered = await a.press(right, /Fields that every word/);
    selectedTab(rendered, "Attributes", true);
    rendered = await a.press(down, /> +Word/);
    selectedTab(rendered, "Attributes", false);
    // Cursor keys in content must not switch sections.
    selectedTab(await a.press(right, /always shown/), "Attributes", false);
    await a.press(down, /> +Meaning/);
    await a.press(" ", /> +Meaning +○ hidden/);
    await a.press(down, /> \+ Add meaning/);
    rendered = await a.press(down, /> +Note/);
    selectedTab(rendered, "Attributes*", false);
    await a.press(down, /> \+ Add optional attribute/);
    rendered = await a.press(down);
    assert.match(plain(rendered), /> \+ Add optional attribute/); // no vertical wrapping
    await a.press(up, /> +Note/); await a.press(up, /> \+ Add meaning/); await a.press(up, /> +Meaning/); await a.press(up, /> +Word/);
    rendered = await a.press(up, /←→ tabs/);
    selectedTab(rendered, "Attributes*", true);
    rendered = await a.press(right, /Organize tags/);
    assert.match(plain(rendered), /^ {4}Topic +● shown +20 tags/m);
    await a.press(down, /> +Topic/);
    await a.press(" ", /Topic +○ hidden/);
    // Long tag lists scroll within the available screen.
    for (let i = 0; i < 20; i++) await a.press(down, new RegExp(`> +Tag ${String(i).padStart(2, "0")}`));
    await a.press(down, /> +\+ Add Topic/);
    rendered = await a.press(down, /> +\+ Add tag type/);
    assert.ok(plain(rendered).trimEnd().split("\n").length < 24);
    rendered = await a.press(down);
    assert.match(plain(rendered), /> +\+ Add tag type/);
    await a.press(up, /> +\+ Add Topic/);
    for (let i = 19; i >= 0; i--) await a.press(up, new RegExp(`> +Tag ${String(i).padStart(2, "0")}`));
    await a.press(up, /> +Topic/);
    rendered = await a.press(up, /←→ tabs/);
    selectedTab(rendered, "Tags*", true);
    await a.press(left, /Fields that every word/);
    assert.match(plain(await a.press(down, /> +Word/)), /Meaning +○ hidden/);
    await a.press(up, /←→ tabs/); await a.press(left, /Daily goal/);
    await a.press(down, /> Name/); await a.press(down, /> Daily goal/); await a.press("\r", /Enter keep edit/); await a.press("0", /Daily goal +0/);
    rendered = await a.press("\r", /positive whole number/); // Rejected while still editing.
    assert.match(plain(rendered), /Enter keep edit/);
    await a.press("\x15"); await a.press("23", /Daily goal +23/);
    selectedTab(await a.press(left), "General", false); // Text cursor navigation keeps focus and section.
    await a.press("\r", /Daily goal \* +23 words per day/);
    assert.equal(a.read((r) => r.getWorkbook(a.workbook.id)?.dailyGoal), null);
    await a.press(up, /> Name/); await a.press(up, /←→ tabs/); await a.press(left, /Text-to-speech/); await a.press(left, /Tier colors/);
    await a.press(down, /> Tier colors/); await a.press(" ", /> Tier colors \* +‹ Off ›/);
    assert.equal(a.read((r) => r.getTierColorsEnabled()), true); // Appearance is staged like every other section.
    await a.press(up, /←→ tabs/); await a.press(left, /Meaning questions/); await a.press(left, /Default import file/);
    await a.press(down, /> Source/); await a.press(" ", /> Source \* +‹ Paste ›/); await a.press(down); await a.press("\r", /Enter keep edit/); await a.press("missing-settings-file.txt"); await a.press("\r", /import file \* missing-settings-file/);
    await a.leave(/Unsaved settings changes/);
    await a.press("\r", /Could not|ENOENT|Cannot|Unable/);
    selectedTab(await a.press(left), "Import*", false);
    assert.equal(a.read((r) => r.getWorkbook(a.workbook.id)?.meaningAttributes[0].visible), true); // Nothing was written.
    await a.press("\r", /Enter keep edit/); await a.press("\x15"); await a.press(a.file); await a.press("\r", /Enter edit/);
    await a.press(down, /> Test data/); await a.press(" ", /> Test data \* +‹ Reset ›/); await a.press(up); await a.press(up, /> Source/);
    await a.press(up, /←→ tabs/); await a.press(right, /Meaning questions/);
    await a.press(down, /> Mode +‹ Learn ›/); await a.press(" ", /> Mode \* +‹ Review ›/); await a.press(" ", /> Mode \* +‹ Auto ›[^]*As many new words a day as your daily goal/);
    await a.press(down, /> Meaning questions/); await a.press(" ", /> Meaning questions \* +‹ Off ›/);
    await a.press(down, /> Sentence questions/); await a.press(" ", /At least one type of question stays on/);
    rendered = await a.press(down, /> Words per test +15/);
    assert.match(plain(rendered), /Sentence questions +‹ On ›/);
    await a.press("\r", /Enter keep edit/); await a.press("\x15"); await a.press("0"); await a.press("\r", /whole number above 0/);
    await a.press("\x15"); await a.press("20"); await a.press("\r", /> Words per test \* +20/);
    await a.press(up); await a.press(up); await a.press(up); selectedTab(await a.press(up, /←→ tabs/), "Test*", true);
    await a.press(right, /Tier colors/); await a.press(right, /Text-to-speech/);
    await a.press(down, /> Text-to-speech/); await a.press(left, /Text-to-speech \* +‹ Off ›/);
    await a.press(up, /←→ tabs/); await a.press(right, /Daily goal/);
    assert.match(plain(await a.press(down)), /Daily goal \* +23/);
    await a.leave(/Unsaved settings changes/);
    await a.press(down); await a.press(down); await a.press("\r", /Daily goal \* +23/); // continue
    rendered = await a.leave(/Unsaved settings changes/);
    assert.match(plain(rendered), /Changed: General, Attributes, Tags, Import, Test, Appearance, TTS/);
    await a.press("\r", /Page 1\/1/);
    a.read((r) => {
      const saved = r.getWorkbook(a.workbook.id)!;
      assert.equal(saved.dailyGoal, 23);
      assert.equal(saved.importFilePath, a.file);
      assert.deepEqual(saved.importDefaults, { source: "paste", preserveTestData: false });
      assert.deepEqual(saved.testSettings, { mode: "auto", types: ["sentence"], words: 20 });
      assert.equal(saved.meaningAttributes[0].visible, false);
      assert.equal(r.listTagTypes(saved.id)[0].visible, false);
      assert.equal(r.getTierColorsEnabled(), false);
      assert.deepEqual(r.getTtsSettings(), { enabled: false, providerId: "windows-sapi-ja" });
    });
  } finally { await a.close(); }
});
