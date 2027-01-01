import assert from "node:assert/strict";
import test from "node:test";
import { stripVTControlCharacters as plain } from "node:util";
import { app, selectedTab, settingsRow, down, esc, left, right, up } from "../../support/settings-app.js";

test("Ctrl+S saves every changed section in place", { timeout: 30_000 }, async () => {
  const a = await app(80);
  try {
    await a.open();
    await a.press("\x13", /No changes to save/);
    await a.press(down, /> Name/); await a.press(down, /> Daily goal/); await a.press("\r", /Enter keep edit/); await a.press("8", /Daily goal +8/);
    await a.press("\x13", /Press Enter to keep this edit/);
    await a.press("\r", /8 words per day/);
    await a.press(up, /> Name/); await a.press(up, /←→ tabs/); await a.press(right, /Fields that every word/);
    await a.press(down, /> +Word/); const meanings = await a.press(down, /> +Meaning/);
    assert.match(plain(meanings), /Meanings {2}1 of 5/);
    assert.match(plain(await a.press("a")), /> +Meaning[^]*Meaning: primary meaning[^]*Enter rename · Space show\/hide · Ctrl\+S save · Esc/); // Only the add rows add.
    await a.press(down, /> \+ Add meaning/);
    const adding = plain(await a.press("\r", /New meaning: type a name/));
    assert.match(adding, /Meanings {2}2 of 5/);
    assert.match(adding, /^ {2}> +○ hidden +new *$/m);
    assert.doesNotMatch(adding, /\+ Add meaning/);
    await a.press("apid", /> apid +○ hidden +new/); // Shortcut letters are typed as text.
    for (let i = 0; i < 3; i++) await a.press("\x7f");
    const typed = await a.press("pt", /> apt +○ hidden/);
    assert.match(settingsRow(typed, "> apt"), /\x1b\[48;2;42;36;64m/);
    assert.match(settingsRow(typed, "> apt"), /\x1b\[47m\x1b\[30m \x1b|\x1b\[30m\x1b\[47m \x1b/); // White block caret.
    await a.press("\r", /> apt +○ hidden +new/);
    await a.press("p", /Save this new meaning before/);
    let rendered = await a.press("\x13", /Saved\./);
    selectedTab(rendered, "Attributes", false);
    assert.doesNotMatch(plain(rendered), /\*|Ctrl\+S/);
    assert.match(plain(rendered), /> apt +○ hidden +\n/);
    a.read((r) => {
      assert.equal(r.getWorkbook(a.workbook.id)?.dailyGoal, 8);
      assert.deepEqual(r.getWorkbook(a.workbook.id)?.meaningAttributes.map(({ label }) => label), ["Meaning", "apt"]);
    });
    // The saved item can be edited again without saving a duplicate.
    await a.press("p", /apt will become the Primary Meaning/);
    await a.press("\x13", /Saved\./);
    await a.press(down, /> +Meaning/); await a.press(down, /> \+ Add meaning/); await a.press(down, /> +Note/);
    let confirming = await a.press("d", /Delete Note\? Its text will be removed from 1 word when you save\./);
    assert.match(settingsRow(confirming, "> Note"), /\x1b\[48;2;74;31;39m.*\x1b\[38;2;255;138;128m/);
    assert.match(plain(confirming), /^ {2}Y delete · Esc cancel/m);
    confirming = await a.press(esc, /Note: your own field/);
    assert.match(settingsRow(confirming, "> Note"), /\x1b\[48;2;42;36;64m.*\x1b\[38;2;197;168;255m/);
    await a.press("d", /Delete Note\?/);
    await a.press("y", /Note will be deleted when you save/);
    await a.press("\x13", /Confirm data removal/);
    await a.press("yes"); rendered = await a.press("\r", /Saved\./);
    assert.doesNotMatch(plain(rendered), /Note/);
    a.read((r) => {
      assert.deepEqual(r.getWorkbook(a.workbook.id)?.meaningAttributes.map(({ label }) => label), ["apt", "Meaning"]);
      assert.equal(r.getEntry(a.entry.id)?.attributes.note, undefined);
    });
    await a.leave(/Page 1\/1/);
  } finally { await a.close(); }
});

test("narrow settings retain the selected tab and discard every draft", { timeout: 30_000 }, async () => {
  const a = await app(40);
  try {
    let rendered = await a.open();
    selectedTab(rendered, "General", true);
    selectedTab(await a.press(down, /> Name/), "General", false);
    await a.press(down, /> Daily goal/);
    await a.press("\r", /Enter keep/); await a.press("8", /Daily goal +8/); await a.press("\r", /8 words per day/);
    await a.press(up, /> Name/); await a.press(up, /←→ tabs/); await a.press(left, /Text-to-speech/); await a.press(left, /Tier colors/);
    await a.press(down, /> Tier colors/); await a.press(" ", /> Tier colors \* +‹ Off ›/);
    await a.press(down, /> Tier-colored selection +‹ Off ›[^]*Has no effect while Tier colors is\s+off/);
    await a.press(down, /> Stars in the list +‹ On ›/);
    await a.press(down, /> Review marks in the list +‹ On ›/);
    rendered = await a.press(down, /> Workbook homepage progress +‹ On ›/);
    assert.match(plain(await a.press(down)), /> Workbook homepage progress/);
    await a.leave(/Unsaved settings changes/);
    await a.press(down); await a.press("\r", /Page 1\/1/);
    a.read((r) => { assert.equal(r.getWorkbook(a.workbook.id)?.dailyGoal, null); assert.equal(r.getTierColorsEnabled(), true); });
    await a.press("/setting"); await a.press("\r", /General +Attributes/);
    await a.press(down, /> Name/); await a.press(down, /> Daily goal/); await a.press("\r", /Enter keep/); await a.press("8"); await a.press("\r", /8 words per day/);
    rendered = await a.press("\x13", /Saved\./);
    selectedTab(rendered, "General", false);
    assert.equal(a.read((r) => r.getWorkbook(a.workbook.id)?.dailyGoal), 8);
    await a.press("\r", /Enter keep/); await a.press("\x15"); await a.press("\r", /No goal/); await a.press("\x13", /Saved\./);
    assert.equal(a.read((r) => r.getWorkbook(a.workbook.id)?.dailyGoal), null);
    await a.leave(/Page 1\/1/);
  } finally { await a.close(); }
});

test("the selected word keeps its tier color, or has it as the background with tier-colored selection", { timeout: 30_000 }, async () => {
  const a = await app(80);
  const bar = (rendered: string) => {
    const row = rendered.split("\n").find((line) => line.includes("\x1b[48;2;") && /^│ #\d+ /.test(plain(line)));
    assert.ok(row, `No selected row: ${plain(rendered)}`);
    return row;
  };
  const violet = /^\x1b\[48;2;42;36;64m/;
  try {
    a.read((r) => {
      const mixed = r.addEntry(a.workbook.id, "mixed", "sometimes right");
      r.completePracticeSession(a.workbook.id, [{ entryId: mixed.id, answers: [false, true] }], "2020-01-01");
      assert.equal(r.getEntry(mixed.id)?.tier, "yellow");
    });
    await a.frame(/> Settings keyboard test/); await a.press("\r", /Page 1\/1/);
    await a.press(up);
    let row = bar(await a.press(up));
    assert.match(row, violet); assert.match(row, /38;2;229;198;95m[^│]*mixed/);
    await a.press("/", /> \//); await a.press("setting", /\/setting/); await a.press("\r", /General +Attributes/);
    await a.press(left, /Text-to-speech/); await a.press(left, /Tier colors/);
    await a.press(down, /> Tier colors/); await a.press(down, /> Tier-colored selection +‹ Off ›/);
    await a.press(" ", /> Tier-colored selection \* +‹ On ›/);
    await a.press("\x13", /Saved\./);
    assert.equal(a.read((r) => r.getTierSelectionEnabled()), true);
    await a.leave(/Page 1\/1/);
    await a.press(up);
    row = bar(await a.press(up));
    assert.match(row, /^\x1b\[48;2;69;58;23m/); assert.match(row, /38;2;255;255;255m[^│]*mixed/);
    row = bar(await a.press(up));
    assert.match(row, /^\x1b\[48;2;51;51;51m/); assert.match(plain(row), /atom.* Tag 00 │/);
    a.read((r) => r.setTierColorsEnabled(false)); // The setting has no effect without tier colors.
    await a.restart();
    await a.frame(/> Settings keyboard test/); await a.press("\r", /Page 1\/1/);
    await a.press(up);
    row = bar(await a.press(up));
    assert.match(row, violet); assert.match(row, /38;2;197;168;255m[^│]*mixed/);
  } finally { await a.close(); }
});
