import assert from "node:assert/strict";
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import test from "node:test";
import { stripVTControlCharacters as plain } from "node:util";
import { app, assertRowFocus, openTts, selectedTab, settingsRow, testTtsOptions, down, left, right, up } from "../../support/settings-app.js";

const GRAY = "\x1b[38;2;138;138;138m";

test("startup and turning speech on check only the local engines that this platform has", { timeout: 30_000 }, async () => {
  const a = await app(64, undefined, { linux: true });
  const requests = () => readFileSync(join(a.directory, "requests.log"), "utf8").trim().split("\n").filter(Boolean);
  try {
    let rendered = await openTts(a);
    assert.match(plain(rendered), /Text-to-speech +‹ Off ›[\s\S]*Japanese\s+Engine +‹ Choose an engine › *\n\s+English/);
    assert.deepEqual(requests(), []);
    rendered = await a.press(down, /> Text-to-speech/);
    assert.match(plain(rendered), /Audio playback requires Windows/);
    await a.press("\r", /> Text-to-speech \* +‹ On ›/);
    await a.press(down, /> Engine[\s\S]*Windows SAPI isn't available on this platform\. Choose another\s+engine\./);
    rendered = await a.press(right, /> Engine \* +‹ VOICEVOX ›/);
    assert.match(plain(rendered), /Status +◐ Unchecked[\s\S]*Voice +四国[^\n]*…[\s\S]*Test voice +▷ requires Windows/);
    assert.match(plain(rendered), /VOICEVOX runs on this computer\. It is used after you save\./);
    assert.deepEqual(requests(), []);
    await a.leave(/Unsaved settings changes/);
    await a.press("\r", /Page 1\/1/);
    assert.deepEqual(requests(), ["/version", "/speakers"]);
    assert.deepEqual(a.read((r) => r.getTtsSettings()), { enabled: true, providerId: "voicevox-ja" });
    await a.restart();
    rendered = await openTts(a);
    assert.match(plain(rendered), /Engine +‹ VOICEVOX ›\s+Status +● ready/);
    assert.deepEqual(requests(), ["/version", "/speakers", "/version", "/speakers"]);
    await a.press(down); await a.press(down, /> Engine/);
    await a.press(left, /‹ Azure Speech ›\s+Status +◐ Unchecked[\s\S]*Azure Speech runs in the cloud/);
  } finally { await a.close(); }
});

test("the arrow keys choose the Japanese engine, and its status follows", { timeout: 30_000 }, async () => {
  const a = await app(80, testTtsOptions);
  try {
    let rendered = await openTts(a);
    assert.match(plain(rendered), /Text-to-speech +‹ On › *\n *\n {2}Japanese *\n {4}Engine +‹ Windows SAPI › *\n {4}Status +● ready *\n/);
    assert.ok(settingsRow(rendered, "Japanese").includes(GRAY));
    rendered = await a.press(down, /> Text-to-speech/);
    assertRowFocus(rendered, "Text-to-speech", "38;2;197;168;255", 58);
    assert.match(plain(rendered), /Space toggle · Esc back to tabs/);
    rendered = await a.press(down, /> Engine/);
    assert.match(plain(rendered), /←→ change · Esc back to tabs/);
    rendered = await a.press(right, /‹ Azure Speech ›\s+Status +○ not configured/);
    assert.match(plain(rendered), /> Engine \*[\s\S]*Azure Speech runs in the cloud\. It is used after you save\.[\s\S]*Ctrl\+S save/);
    await a.press(" ", /‹ VOICEVOX ›\s+Status +✗ unreachable/);
    rendered = await a.press(down, /> Status/);
    assertRowFocus(rendered, "Status", "38;2;255;138;128", 58);
    assert.match(plain(rendered), /Enter check/);
    await a.press(up, /> Engine/);
    rendered = await a.press(right, /> Engine +‹ Windows SAPI ›/);
    assert.doesNotMatch(plain(rendered), /Ctrl\+S/);
    rendered = await a.press(down, /> Status/);
    assertRowFocus(rendered, "Status", "38;2;63;193;63", 58);
    assert.match(plain(await a.press(down)), /> Status/);
    rendered = await a.leave(/Settings closed/);
    assert.match(plain(rendered), /Active TTS: windows-sapi-ja/);
  } finally { await a.close(); }
});

test("shared Save turns speech off with the other sections, and remembers the chosen engine", { timeout: 30_000 }, async () => {
  const a = await app(80, testTtsOptions);
  try {
    await openTts(a);
    await a.press(down, /> Text-to-speech/);
    await a.press(down, /> Engine/);
    await a.press(left, /> Engine \* +‹ VOICEVOX ›/);
    await a.press(up, /> Text-to-speech/);
    let rendered = await a.press(right, /> Text-to-speech \* +‹ Off ›/);
    assert.match(plain(rendered), /Active TTS: windows-sapi-ja/);
    assert.deepEqual(a.read((r) => r.getTtsSettings()), { enabled: true, providerId: "windows-sapi-ja" });
    for (const label of ["Engine *", "Status"]) assert.ok(settingsRow(rendered, label).includes(GRAY));
    assert.match(plain(await a.press(down)), /> Text-to-speech/); // The gray rows are skipped.
    await a.press(up, /←→ tabs/);
    await a.press(right, /Daily goal/); await a.press(down, /> Name/); await a.press(down, /> Daily goal/);
    await a.press("\r", /Enter keep edit/); await a.press("7"); await a.press("\r", /7 words per day/);
    await a.leave(/Unsaved settings changes/);
    rendered = await a.press("\r", /Settings closed/);
    assert.match(plain(rendered), /Active TTS: null/);
    a.read((r) => {
      assert.deepEqual(r.getTtsSettings(), { enabled: false, providerId: "voicevox-ja" });
      assert.equal(r.getWorkbook(a.workbook.id)?.dailyGoal, 7);
    });
    await a.restart();
    rendered = await openTts(a);
    assert.match(plain(rendered), /Active TTS: null[\s\S]*‹ Off ›[\s\S]*‹ VOICEVOX ›/);
    await a.press(down, /> Text-to-speech/);
    await a.press("\r", /‹ On ›/);
    rendered = await a.press("\x13", /Saved\./);
    assert.match(plain(rendered), /Active TTS: voicevox-ja/);
    assert.deepEqual(a.read((r) => r.getTtsSettings()), { enabled: true, providerId: "voicevox-ja" });
  } finally { await a.close(); }
});

test("Discard drops the engine choice and the changes to the engines", { timeout: 30_000 }, async () => {
  const a = await app(80, testTtsOptions, { engineSettings: true });
  try {
    await openTts(a);
    await a.press(down); await a.press(down, /> Engine/);
    await a.press(right, /‹ Azure Speech ›/); await a.press(right, /‹ VOICEVOX ›/);
    for (const row of [/> Status/, /> Endpoint/, /> Voice/, /> Speed/]) await a.press(down, row);
    await a.press(right, /> Speed \* +‹ 1\.1× ›/);
    await a.leave(/Unsaved settings changes/);
    await a.press(down, /> Discard changes/);
    const discarded = await a.press("\r", /Settings closed/);
    assert.match(plain(discarded), /Active TTS: windows-sapi-ja/);
    assert.deepEqual(a.read((r) => r.getTtsSettings()), { enabled: true, providerId: "windows-sapi-ja" });
    assert.equal(existsSync(join(a.directory, "tts-voicevox.json")), false);
  } finally { await a.close(); }
});

test("shared Save rejects an engine that is not set up without writing other changes", { timeout: 30_000 }, async () => {
  const a = await app(80, testTtsOptions);
  try {
    await openTts(a);
    await a.press(down); await a.press(down, /> Engine/);
    await a.press(right, /‹ Azure Speech ›/);
    await a.press(up); await a.press(up, /←→ tabs/);
    await a.press(right, /Daily goal/); await a.press(down, /> Name/); await a.press(down, /> Daily goal/);
    await a.press("\r", /Enter keep edit/); await a.press("8"); await a.press("\r", /8 words per day/);
    await a.leave(/Unsaved settings changes/);
    const rendered = await a.press("\r", /Azure Speech: Azure Speech key missing\./);
    assert.match(plain(rendered), /Active TTS: windows-sapi-ja[\s\S]*Engine \* +‹ Azure Speech ›/);
    a.read((r) => {
      assert.deepEqual(r.getTtsSettings(), { enabled: true, providerId: "windows-sapi-ja" });
      assert.equal(r.getWorkbook(a.workbook.id)?.dailyGoal, null);
    });
  } finally { await a.close(); }
});

test("at 40 columns, the TTS rows fit and reverting the toggle leaves settings clean", { timeout: 30_000 }, async () => {
  const a = await app(40, testTtsOptions);
  try {
    let rendered = await openTts(a);
    assert.match(plain(rendered), /^ {4}Engine +‹ Windows SAPI › *$/m);
    await a.press("\r", /> Text-to-speech/);
    await a.press(left, /> Text-to-speech \* +‹ Off ›/);
    await a.press(right, /> Text-to-speech +‹ On ›/);
    rendered = await a.press(down, /> Engine/);
    assertRowFocus(rendered, "Engine", "38;2;197;168;255", 40);
    await a.press(up, /> Text-to-speech/);
    selectedTab(await a.press(up, /←→ tabs/), "TTS", true);
    rendered = await a.leave(/Settings closed/);
    assert.doesNotMatch(plain(rendered), /Unsaved settings changes/);
    assert.deepEqual(a.read((r) => r.getTtsSettings()), { enabled: true, providerId: "windows-sapi-ja" });
  } finally { await a.close(); }
});
