import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import test from "node:test";
import { stripVTControlCharacters as plain } from "node:util";
import { displayWidth } from "../../../src/ui/text-layout.js";
import { app, assertTtsFocus, openTts, SELECTED_ROW, selectedTab, settingsRow, testTtsOptions, ttsDetails, down, esc, left, right, up } from "../../support/settings-app.js";

test("interactive startup and committed enable check only supported local engines", { timeout: 30_000 }, async () => {
  const a = await app(64, undefined, false, false, true);
  const requests = () => readFileSync(join(a.directory, "requests.log"), "utf8").trim().split("\n").filter(Boolean);
  try {
    let rendered = await openTts(a);
    assert.doesNotMatch(plain(rendered), /^\s*[>\s]*Windows SAPI\s+[○◐●✗!…] /m);
    assert.match(plain(rendered), /Windows SAPI isn't available on this platform\. Choose another\s+engine\./);
    assert.match(plain(rendered), /Audio playback requires Windows/);
    assert.match(plain(rendered), /VOICEVOX\s+◐ Unchecked/);
    assert.match(plain(rendered), /Azure Speech\s+◐ Unchecked/);
    const voicevoxRow = plain(settingsRow(rendered, "VOICEVOX"));
    const azureRow = plain(settingsRow(rendered, "Azure Speech"));
    assert.match(voicevoxRow, /四国.*… · 1\.0× {3}local$/);
    assert.equal(displayWidth(plain(settingsRow(rendered, "Hosting"))), 64);
    assert.equal(displayWidth(voicevoxRow.slice(0, -5)), displayWidth(azureRow.slice(0, -5)));
    assert.deepEqual(requests(), []);
    await a.press(down, /> Text-to-speech/);
    await a.press("\r", /‹ Enabled ›/);
    rendered = await a.press(down, /Setup complete/);
    assertTtsFocus(rendered, "VOICEVOX", "36", 64);
    assert.deepEqual(requests(), []);
    await a.leave(/Unsaved settings changes/);
    await a.press("\r", /Page 1\/1/);
    assert.deepEqual(requests(), ["/version", "/speakers"]);
    assert.deepEqual(a.read((r) => r.getTtsSettings()), { enabled: true, providerId: "windows-sapi-ja" });
    await a.restart();
    rendered = await openTts(a);
    assert.match(plain(rendered), /VOICEVOX\s+● ready/);
    assert.match(plain(rendered), /Azure Speech\s+◐ Unchecked/);
    assert.deepEqual(requests(), ["/version", "/speakers", "/version", "/speakers"]);
  } finally { await a.close(); }
});

test("TTS shows engine metadata, the engine in use separately from focus", { timeout: 30_000 }, async () => {
  const a = await app(80, testTtsOptions);
  try {
    let rendered = await openTts(a);
    assert.match(plain(rendered), /Text-to-speech\s+‹ Enabled ›\s+JAPANESE ENGINE\s+Model\s+Status\s+Voice\s+Hosting\s+VOICEVOX\s+✗ unreachable\s+—\s+local\s+Windows SAPI in use\s+● ready\s+automatic\s+local\s+Azure Speech\s+○ not configured\s+—\s+cloud/);
    assert.doesNotMatch(plain(rendered), /✓/);
    assert.match(settingsRow(rendered, "Windows SAPI"), /\x1b\[1mWindows SAPI\x1b\[22m/);
    assert.match(settingsRow(rendered, "Windows SAPI"), /\x1b\[38;2;197;168;255m in use/);
    assert.doesNotMatch(plain(rendered), /CACHE/);
    assert.match(plain(settingsRow(rendered, "Azure Speech")), /○ not configured {3}—/);
    const modelHeader = plain(settingsRow(rendered, "Hosting"));
    assert.match(settingsRow(rendered, "Hosting"), /\x1b\[38;2;138;138;138m/);
    assert.equal(modelHeader.indexOf("Status"), plain(settingsRow(rendered, "Windows SAPI")).indexOf("●"));
    assert.equal(modelHeader.indexOf("Hosting"), plain(settingsRow(rendered, "Windows SAPI")).indexOf("local"));
    assert.match(plain(settingsRow(rendered, "Windows SAPI")), /^ {4}Windows SAPI in use {5}● ready.*automatic {3}local$/);
    assert.ok(displayWidth(modelHeader) < 80);
    assert.deepEqual(ttsDetails(rendered), ["", ""]);
    assert.doesNotMatch(plain(rendered), /Using model|Disabled/);
    rendered = await a.press(down, /> Text-to-speech/);
    assertTtsFocus(rendered, "Text-to-speech", "38;2;197;168;255", 80);
    assert.ok(!settingsRow(rendered, "Windows SAPI").includes(SELECTED_ROW));
    assert.deepEqual(ttsDetails(rendered), ["", ""]);
    rendered = await a.press(down, /> +VOICEVOX/);
    assertTtsFocus(rendered, "VOICEVOX", "38;2;255;138;128", 80);
    assert.ok(!settingsRow(rendered, "Text-to-speech").includes(SELECTED_ROW));
    assert.match(plain(settingsRow(rendered, "Windows SAPI")), /Windows SAPI in use/);
    assert.deepEqual(ttsDetails(rendered), ["", "✗ unreachable", ""]);
    assert.match(plain(rendered), /Enter use/);
    rendered = await a.press(down, /> {3}Windows SAPI in use/);
    assertTtsFocus(rendered, "Windows SAPI", "38;2;63;193;63", 80);
    assert.match(settingsRow(rendered, "Windows SAPI"), /\x1b\[1mWindows SAPI\x1b\[22m/);
    assert.deepEqual(ttsDetails(rendered), ["", "● ready", ""]);
    await a.press(down, /> +Azure Speech/);
    rendered = await a.press(down);
    const row = settingsRow(rendered, "Azure Speech");
    assert.match(plain(row), /> +Azure Speech/);
    assertTtsFocus(rendered, "Azure Speech", "38;2;176;176;176", 80);
    assert.deepEqual(ttsDetails(rendered), ["", "○ not configured", "Press C to configure.", ""]);
    await a.press("\r", /Press C to configure/);
    rendered = await a.leave(/Settings closed/);
    assert.doesNotMatch(plain(rendered), /Unsaved settings changes/);
    assert.match(plain(rendered), /Active TTS: windows-sapi-ja/);
  } finally { await a.close(); }
});

test("shared Save disables TTS, remembers a staged engine, and restores it when re-enabled after restart", { timeout: 30_000 }, async () => {
  const a = await app(80, testTtsOptions);
  try {
    await openTts(a);
    await a.press(down, /> Text-to-speech/);
    await a.press(down, /> +VOICEVOX/);
    let rendered = await a.press("\r", /\(VOICEVOX pending save\)/);
    assert.match(plain(settingsRow(rendered, "Windows SAPI")), /Windows SAPI in use/);
    assert.doesNotMatch(plain(settingsRow(rendered, ">   VOICEVOX")), /VOICEVOX in use/);
    await a.press(up, /> Text-to-speech/);
    rendered = await a.press(right, /‹ Disabled › \(pending save\)/);
    assert.match(plain(rendered), /Active TTS: windows-sapi-ja/);
    assert.deepEqual(a.read((r) => r.getTtsSettings()), { enabled: true, providerId: "windows-sapi-ja" });
    for (const label of ["ENGINE", "Model", "VOICEVOX", "Windows SAPI", "Azure Speech", "Voice"]) {
      const row = settingsRow(rendered, label);
      assert.match(row, /\x1b\[38;2;138;138;138m/);
      assert.ok(!row.includes(SELECTED_ROW));
    }
    assert.match(plain(rendered), /Windows SAPI in use/);
    assert.match(plain(await a.press(down)), /> Text-to-speech/);
    await a.press(up, /←→ tabs/);
    await a.press(right, /Daily goal/); await a.press(down, /> Name/); await a.press(down, /> Daily goal/);
    await a.press("\r", /Enter keep edit/); await a.press("7"); await a.press("\r", /7 words per day/);
    await a.leave(/Unsaved settings changes/);
    await a.press(esc, /7 words per day/); // Continue preserves the draft.
    await a.leave(/Unsaved settings changes/);
    rendered = await a.press("\r", /Settings closed/);
    assert.match(plain(rendered), /Active TTS: null/);
    a.read((r) => {
      assert.deepEqual(r.getTtsSettings(), { enabled: false, providerId: "voicevox-ja" });
      assert.equal(r.getWorkbook(a.workbook.id)?.dailyGoal, 7);
    });
    await a.restart();
    rendered = await openTts(a);
    assert.match(plain(rendered), /Active TTS: null/);
    assert.match(plain(rendered), /‹ Disabled ›/);
    assert.doesNotMatch(plain(rendered), / in use/);
    await a.press(down, /> Text-to-speech/);
    await a.press("\r", /‹ Enabled ›/);
    await a.leave(/Unsaved settings changes/);
    rendered = await a.press("\r", /Settings closed/);
    assert.match(plain(rendered), /Active TTS: voicevox-ja/);
    assert.deepEqual(a.read((r) => r.getTtsSettings()), { enabled: true, providerId: "voicevox-ja" });
    await a.restart();
    rendered = await openTts(a);
    assert.match(plain(settingsRow(rendered, "VOICEVOX")), /VOICEVOX in use/);
  } finally { await a.close(); }
});

test("discarding a TTS draft preserves the database and active router", { timeout: 30_000 }, async () => {
  const a = await app(80, testTtsOptions);
  try {
    await openTts(a);
    await a.press(down); await a.press(down, /> +VOICEVOX/);
    await a.press("\r", /\(VOICEVOX pending save\)/);
    await a.press(up); await a.press(left, /‹ Disabled ›/);
    await a.leave(/Unsaved settings changes/);
    await a.press(down);
    const discarded = await a.press("\r", /Settings closed/);
    assert.match(plain(discarded), /Active TTS: windows-sapi-ja/);
    assert.deepEqual(a.read((r) => r.getTtsSettings()), { enabled: true, providerId: "windows-sapi-ja" });
  } finally { await a.close(); }
});

test("shared Save rejects a staged model with invalid configuration without writing other changes", { timeout: 30_000 }, async () => {
  const a = await app(80, testTtsOptions, true);
  try {
    await openTts(a);
    await a.press(down); await a.press(down, /> +VOICEVOX/);
    await a.press("\r", /\(VOICEVOX pending save\)/);
    await a.press(up); await a.press(up, /←→ tabs/);
    await a.press(right, /Daily goal/); await a.press(down, /> Name/); await a.press(down, /> Daily goal/);
    await a.press("\r", /Enter keep edit/); await a.press("8"); await a.press("\r", /8 words per day/);
    await a.leave(/Unsaved settings changes/);
    const rendered = await a.press("\r", /Press C to configure/);
    assert.match(plain(rendered), /Active TTS: windows-sapi-ja/);
    assert.match(plain(rendered), /VOICEVOX\s+○ not configured\s+—\s+local/);
    a.read((r) => {
      assert.deepEqual(r.getTtsSettings(), { enabled: true, providerId: "windows-sapi-ja" });
      assert.equal(r.getWorkbook(a.workbook.id)?.dailyGoal, null);
    });
  } finally { await a.close(); }
});

test("at 40 columns, the TTS fields fit and reverting the toggle leaves settings clean", { timeout: 30_000 }, async () => {
  const a = await app(40, testTtsOptions);
  try {
    let rendered = await openTts(a);
    assert.match(plain(rendered), /^ {4}Windows SAPI in use ● ready *$/m);
    assert.match(plain(rendered), /Azure Speech\s+○ not configured *$/m);
    assert.doesNotMatch(plain(rendered), /Hosting/);
    await a.press("\r", /> Text-to-speech/);
    rendered = await a.press(left, /‹ Disabled ›/);
    assert.match(plain(rendered), /\(pending save\)/);
    await a.press(right, /‹ Enabled ›/);
    await a.press(down, /> +VOICEVOX/);
    rendered = await a.press(down, /automatic · local/);
    assert.match(plain(rendered), /> {3}Windows SAPI in use/);
    assertTtsFocus(rendered, "Windows SAPI", "38;2;63;193;63", 40);
    assert.match(plain(rendered), /↑↓ · Enter use · R recheck · Esc/);
    await a.press("\r");
    await a.press(up, /> +VOICEVOX/);
    await a.press(up, /> Text-to-speech/);
    selectedTab(await a.press(up, /←→ tabs/), "TTS", true);
    rendered = await a.leave(/Settings closed/);
    assert.doesNotMatch(plain(rendered), /Unsaved settings changes/);
    assert.deepEqual(a.read((r) => r.getTtsSettings()), { enabled: true, providerId: "windows-sapi-ja" });
  } finally { await a.close(); }
});
