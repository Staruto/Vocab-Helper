import assert from "node:assert/strict";
import { existsSync, mkdirSync, readFileSync, rmdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import test from "node:test";
import { setTimeout as delay } from "node:timers/promises";
import { stripVTControlCharacters as plain } from "node:util";
import { app, openTts, testTtsOptions, down, esc, left, right, up } from "../../support/settings-app.js";

type SettingsApp = Awaited<ReturnType<typeof app>>;
const save = "\x13", clear = "\x15";
const engineSettings = { engineSettings: true };
const fileOf = (a: SettingsApp, name: string): string => join(a.directory, name);
const readJson = (a: SettingsApp, name: string): unknown => JSON.parse(readFileSync(fileOf(a, name), "utf8"));
const requests = (a: SettingsApp, path: string): number => readFileSync(fileOf(a, "requests.log"), "utf8").trim().split("\n").filter((line) => line === path).length;

/** Chooses an engine, starting from Windows SAPI. */
async function chooseEngine(a: SettingsApp, key: string, ...names: string[]): Promise<void> {
  await openTts(a);
  await a.press(down, /> Text-to-speech/);
  await a.press(down, /> Engine/);
  for (const name of names) await a.press(key, new RegExp(`> Engine \\* +‹ ${name} ›`));
}
async function goTo(a: SettingsApp, key: string, ...labels: string[]): Promise<string> {
  let rendered = "";
  for (const label of labels) rendered = await a.press(key, new RegExp(`> ${label}`));
  return rendered;
}
/** Replaces the text of the selected row. */
async function type(a: SettingsApp, text: string, expected: RegExp): Promise<string> {
  await a.press("\r", /Enter keep/);
  await a.press(clear);
  if (text) await a.press(text);
  return a.press("\r", expected);
}

test("VOICEVOX is set up, tested, and chosen with one save", { timeout: 30_000 }, async () => {
  const a = await app(80, testTtsOptions, engineSettings);
  try {
    await chooseEngine(a, left, "AivisSpeech", "VOICEVOX");
    let rendered = await a.press(save, /VOICEVOX: Choose a voice first\./);
    assert.match(plain(rendered), /Status +○ not configured · Choose a voice first\.\s+Endpoint +http:\/\/127\.0\.0\.1:50021\s+Voice +Choose voice…\s+Speed +‹ 1\.0× ›\s+Test voice +▷ not configured/);
    await goTo(a, down, "Status", "Endpoint");
    await type(a, "127.0.0.1", /Enter an HTTP or HTTPS endpoint/); // Refused while still editing.
    await a.press(clear); await a.press("http://127.0.0.1:50022/");
    await a.press("\r", /> Endpoint \* +http:\/\/127\.0\.0\.1:50022 /);

    await goTo(a, down, "Voice");
    rendered = await a.press("\r", /Check the endpoint and that VOICEVOX is running[\s\S]*Enter try again · Esc back/);
    assert.match(plain(rendered), /General +Attributes/); // The tabs stay.
    await a.press("\r", /VOICEVOX voices {2}1 of 2[\s\S]*> 四国めたん +ノーマル, あまあま\s+ずんだもん +ノーマル/);
    await goTo(a, down, "ずんだもん");
    await goTo(a, up, "四国めたん");
    await a.press("\r", /VOICEVOX › 四国めたん {2}1 of 2/);
    await a.press(save, /Press Enter to choose a voice, then press Ctrl\+S\./);
    await a.press(esc, /VOICEVOX voices {2}1 of 2/);
    await a.press("\r", /> ノーマル/);
    rendered = await a.press("\r", /> Voice \* +四国めたん › ノーマル/);
    assert.match(plain(rendered), /Status +◐ checked when you save/);
    await goTo(a, down, "Speed");
    await a.press(right, /1\.1×/); await a.press(right, /> Speed \* +‹ 1\.2× ›/);
    await goTo(a, down, "Test voice +▶ play sample");
    await a.press("\r", /The sample has ended/);
    assert.equal(existsSync(fileOf(a, "tts-voicevox.json")), false);

    await a.press(save, /Saved\./);
    rendered = await a.frame(/Status +● ready/);
    assert.match(plain(rendered), /Active TTS: voicevox-ja/);
    assert.doesNotMatch(plain(rendered), / \* |Ctrl\+S/);
    assert.equal(requests(a, "/version"), 1);
    assert.deepEqual(a.read((repository) => repository.getTtsSettings()), { enabled: true, providerId: "voicevox-ja" });
    const voice = { endpoint: "http://127.0.0.1:50022", styleId: 0, character: "四国めたん", style: "ノーマル", speakerUuid: "metan" };
    assert.deepEqual(readJson(a, "tts-voicevox.json"), { endpoint: "http://127.0.0.1:50022", voice, speed: 1.2 });

    await goTo(a, up, "Speed", "Voice", "Endpoint", "Status");
    await a.press("\r", /Checking again\./);
    await a.frame(/It was checked just now\./);
    assert.equal(requests(a, "/version"), 2);

    await goTo(a, down, "Endpoint", "Voice", "Speed");
    await a.press(right, /> Speed \* +‹ 1\.3× ›/);
    rendered = await a.press(left, /> Speed +‹ 1\.2× ›/); // Back to the saved value, so nothing is left to save.
    assert.match(plain(rendered), /Status +● ready/);
    await goTo(a, up, "Voice", "Endpoint");
    rendered = await type(a, "", /> Endpoint \* +http:\/\/127\.0\.0\.1:50021 /); // Empty is the default, which has no voice yet.
    assert.match(plain(rendered), /Status +○ not configured · Choose a voice first\.[\s\S]*Voice \* +Choose voice…/);
    await a.leave(/Unsaved settings changes/);
    await goTo(a, down, "Discard changes");
    await a.press("\r", /Settings closed/);
    assert.deepEqual(readJson(a, "tts-voicevox.json"), { endpoint: "http://127.0.0.1:50022", voice, speed: 1.2 });
  } finally { await a.close(); }
});

test("Azure is checked when its settings are saved, and its key never shows", { timeout: 30_000 }, async () => {
  const a = await app(80, testTtsOptions, engineSettings);
  const checks = (): number => requests(a, "/cognitiveservices/voices/list");
  try {
    await chooseEngine(a, right, "Azure Speech");
    await goTo(a, down, "Status", "Region");
    let rendered = await a.frame(/VOCAB_HELPER_AZURE_SPEECH_KEY is set\./);
    await type(a, "bad.region", /Enter an Azure region/);
    await a.press(clear); await a.press("japaneast");
    await a.press("\r", /> Region \* +japaneast/);
    await goTo(a, down, "Voice +ja-JP-NanamiNeural", "Test voice");
    rendered += await a.press("\r", /The sample has ended/);
    rendered += await a.press(save, /Status +● ready/);
    assert.doesNotMatch(plain(rendered), /secret-not-for-terminal-output/);
    assert.equal(checks(), 1);
    await goTo(a, up, "Voice");
    await type(a, "ja-JP-KeitaNeural", /> Voice \* +ja-JP-KeitaNeural/);
    assert.equal(checks(), 1);
    await a.press(save, /Status +● ready/);
    assert.equal(checks(), 2);
    assert.deepEqual(readJson(a, "tts-azure.json"), { region: "japaneast", voice: "ja-JP-KeitaNeural" });
    await type(a, "", /> Voice \* +ja-JP-NanamiNeural/);
    await a.press(save, /Status +● ready/);
    assert.deepEqual(readJson(a, "tts-azure.json"), { region: "japaneast" });
  } finally { await a.close(); }
});

test("a file that cannot be written or read keeps the changes to an engine on the page", { timeout: 30_000 }, async () => {
  const a = await app(40, testTtsOptions, engineSettings);
  const file = fileOf(a, "tts-azure.json");
  try {
    await chooseEngine(a, right, "Azure Speech");
    await goTo(a, down, "Status", "Region");
    await a.frame(/_KEY not set\./);
    await type(a, "japaneast", /> Region \* +japaneast/);
    await goTo(a, up, "Status", "Engine");
    await a.press(left, /> Engine +‹ Windows SAPI ›[\s\S]*Also changed: Azure\s+Speech\./); // The region is saved without using Azure.
    await a.press(up, /> Text-to-speech/); await a.press(up, /←→ tabs/);
    await a.press(right, /Daily goal/); await a.press(down, /> Name/); await a.press(down, /> Daily goal/);
    await type(a, "9", /9 words per day/);
    mkdirSync(file);
    const rendered = await a.press(save, /Could not save engine settings/);
    assert.match(plain(rendered), /TTS\*/);
    assert.equal(a.read((repository) => repository.getWorkbook(a.workbook.id)?.dailyGoal), 9);
    rmdirSync(file);
    await a.press(save, /Saved\./);
    assert.deepEqual(readJson(a, "tts-azure.json"), { region: "japaneast" });
    assert.equal(existsSync(fileOf(a, "requests.log")), false);

    writeFileSync(file, "{ not JSON");
    await a.restart();
    await chooseEngine(a, right, "Azure Speech");
    await a.press(down, /> Status +○ not configured *\n[\s\S]*Could not read saved engine settings\./);
    await goTo(a, down, "Region", "Voice");
    await a.press("\r", /Enter keep/);
    await a.press("\r", /Voice +ja-JP-NanamiNeural/); // Keeping a value is enough to replace the file.
    await goTo(a, up, "Region", "Status", "Engine");
    await a.press(left, /> Engine +‹ Windows SAPI ›/);
    await a.press(save, /Saved\./);
    assert.deepEqual(readJson(a, "tts-azure.json"), { voice: "ja-JP-NanamiNeural" });
  } finally { await a.close(); }
});

test("AivisSpeech has its own voice, and Phonon speaks English once its program is set", { timeout: 30_000 }, async () => {
  const a = await app(80, testTtsOptions, engineSettings);
  try {
    await chooseEngine(a, left, "AivisSpeech");
    await goTo(a, down, "Status", "Endpoint +http://127.0.0.1:10101", "Voice +Choose voice…");
    await a.press("\r", /Check the endpoint and that AivisSpeech is running/);
    await a.press("\r", /AivisSpeech voices/);
    await a.press("\r", /AivisSpeech › 四国めたん/);
    await a.press("\r", /> Voice \* +四国めたん › ノーマル/);

    await goTo(a, down, "Speed", "Test voice");
    let rendered = await a.press(down, /English {2}Phonon\s+> Status +◐ Unchecked\s+Program +ptts\s+Voice +Harper\s+Test voice +▶ play sample/);
    await a.press("\r", /not configured · Phonon was not found\.[\s\S]*Install it, then set its program in Settings › TTS\./);
    await goTo(a, down, "Program", "Voice");
    await a.press("\r", /Phonon was not found/);
    await a.press(esc, /> Voice +Harper/);
    await goTo(a, up, "Program");
    await type(a, '"C:\\Tools\\ptts.exe"', /> Program \* +C:\\Tools\\ptts\.exe/);
    await goTo(a, down, "Voice");
    await a.press("\r", /Phonon voices {2}1 of 2[\s\S]*> Harper +current · Modern and friendly\.\s+Maeve +British\./);
    await goTo(a, down, "Maeve");
    await a.press("\r", /> Voice \* +Maeve/);
    await goTo(a, down, "Test voice");
    await a.press("\r", /The sample has ended/);
    await a.press(save, /Saved\./);
    await delay(400);
    rendered = await a.press(up, /> Voice/);
    assert.equal(plain(rendered).match(/Status +● ready/g)?.length, 2);
    assert.deepEqual(readJson(a, "tts-phonon.json"), { program: "C:\\Tools\\ptts.exe", voice: "Maeve" });
    assert.equal((readJson(a, "tts-aivisspeech.json") as { voice: { endpoint: string } }).voice.endpoint, "http://127.0.0.1:10101");
    assert.equal(existsSync(fileOf(a, "tts-voicevox.json")), false);
  } finally { await a.close(); }
});
