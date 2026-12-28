import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { once } from "node:events";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { setTimeout as delay } from "node:timers/promises";
import { stripVTControlCharacters as plain } from "node:util";
import displayWidth from "string-width";
import { VocabularyRepository } from "../../src/data/db.js";
import { createPresetAttributes } from "../../src/domain/attributes.js";
import { hintLines } from "../../src/ui/components/setting-rows.js";
import { settingsTabWindow } from "../../src/ui/screens/settings/settings-navigation.js";
import type { TtsEngineStatusStore } from "../../src/tts/tts-status.js";

const up = "\x1b[A", down = "\x1b[B", left = "\x1b[D", right = "\x1b[C", esc = "\x1b";

test("settings row shows all sections whenever their labels fit", () => {
  const allChanged = Array.from({ length: 6 }, () => true);
  for (let selected = 0; selected < 6; selected++) {
    assert.deepEqual(settingsTabWindow(57, selected), [0, 1, 2, 3, 4, 5]);
    assert.deepEqual(settingsTabWindow(63, selected, allChanged), [0, 1, 2, 3, 4, 5]);
    assert.ok(settingsTabWindow(62, selected, allChanged).length < 6);
    assert.ok(settingsTabWindow(40, selected, allChanged).includes(selected));
  }
});

test("key hints shorten from the left and keep the last ones", () => {
  const hints = [["↑↓ select", "↑↓"], ["Enter rename", "Enter"], "A add", ["Esc back to tabs", "Esc"]] as const;
  assert.deepEqual(hintLines(hints, 60), ["↑↓ select | Enter rename | A add | Esc back to tabs"]);
  assert.deepEqual(hintLines(hints, 45), ["↑↓ | Enter rename | A add | Esc back to tabs"]);
  assert.deepEqual(hintLines(hints, 25), ["↑↓ | Enter | A add | Esc"]);
  assert.deepEqual(hintLines(hints, 20), ["Enter | A add | Esc"]);
  assert.deepEqual(hintLines(hints, 30, 2), ["↑↓ select | Enter rename", "A add | Esc back to tabs"]);
});
type EngineOption = ReturnType<TtsEngineStatusStore["getOptions"]>[number];
type TestEngine = Pick<EngineOption, "id" | "label" | "modelName" | "hosting"> & { state: EngineOption["status"]["state"] };

async function app(width: number, ttsOptions?: readonly TestEngine[], invalidOnSave = false, editEngineConfig = false, useLinuxTts = false) {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-settings-screen-"));
  const path = join(directory, "vocab.db");
  const file = join(directory, "words.txt");
  const r = new VocabularyRepository(path);
  const workbook = r.createConfiguredWorkbook({
    name: "Settings keyboard test", vocabularyKind: "non_language", vocabularyLabel: "Word", vocabularyLanguageCode: null,
    meaningAttributes: [{ position: 1, label: "Meaning", languageCode: null }], presetAttributes: [],
    optionalAttributes: [{ key: "note", role: "optional", label: "Note", languageCode: null, required: false, visible: false, displayOrder: 1 }],
    tagTypes: [{ name: "Topic", visible: true, tags: Array.from({ length: 20 }, (_, index) => ({ name: `Tag ${String(index).padStart(2, "0")}` })) }],
  });
  const entry = r.addEntry(workbook.id, "atom", "small", ["small"], { note: "stored note" }, [r.listTagTypes(workbook.id)[0].tags[0].id]);
  const requestLog = join(directory, "requests.log");
  if (useLinuxTts) {
    r.updateWorkbookSettingsSections(workbook.id, { tts: { enabled: false, providerId: "windows-sapi-ja" } });
    const configDir = join(directory, "vocabhelper");
    mkdirSync(configDir);
    writeFileSync(join(configDir, "tts-azure.json"), JSON.stringify({ region: "japaneast" }));
    writeFileSync(join(configDir, "tts-voicevox.json"), JSON.stringify({ voice: {
      endpoint: "http://127.0.0.1:50021", styleId: 0, character: "四国めたん".repeat(6), style: "ノーマル",
    } }));
    writeFileSync(requestLog, "");
  }
  r.close();
  writeFileSync(file, "Word: atom\nMeaning: small\n");
  const script = `
    process.stdin.isTTY = true; process.stdin.setRawMode = () => {};
    process.stdout.isTTY = true; process.stdout.columns = ${width}; process.stdout.rows = 24;
    ${ttsOptions ? `
      const { default: React, useState } = await import("react");
      const { Box, Text, render } = await import("ink");
      const { SettingsScreen } = await import(${JSON.stringify(new URL("../../src/ui/screens/settings/settings-screen.tsx", import.meta.url).href)});
      const { VocabularyBackend } = await import(${JSON.stringify(new URL("../../src/data/backend.ts", import.meta.url).href)});
      const { NullTtsProvider, RecordingTtsProvider, TtsRouter } = await import(${JSON.stringify(new URL("../../src/tts/tts.ts", import.meta.url).href)});
      const { TtsEngineConfigStore } = await import(${JSON.stringify(new URL("../../src/tts/tts-engine-config.ts", import.meta.url).href)});
      const { createTtsProviderCatalog, createTtsVoicePreview, providerIdForEditor } = await import(${JSON.stringify(new URL("../../src/tts/tts-catalog.ts", import.meta.url).href)});
      const { TtsEngineStatusStore } = await import(${JSON.stringify(new URL("../../src/tts/tts-status.ts", import.meta.url).href)});
      const { appendFileSync } = await import("node:fs");
      const backend = new VocabularyBackend();
      const saved = backend.getTtsSettings();
      const engines = ${JSON.stringify(ttsOptions)}.map(option => ({
        ...option,
        provider: new RecordingTtsProvider(["JP"]),
      }));
      const store = new TtsEngineConfigStore(${JSON.stringify(directory)});
      let speakerFetches = 0;
      const wav = Buffer.from("524946462600000057415645666d74201000000001000100c05d000080bb00000200100064617461020000000000", "hex");
      const fetchOriginal = globalThis.fetch;
      if (${editEngineConfig}) globalThis.fetch = async (url, init) => {
        if (new URL(url).protocol === "data:") return fetchOriginal(url, init);
        appendFileSync(${JSON.stringify(join(directory, "requests.log"))}, new URL(url).pathname + "\\n");
        if (url.endsWith("/version")) {
          await new Promise((resolve) => setTimeout(resolve, 350));
          return Response.json("0.24.0");
        }
        if (url.endsWith("/voices/list")) return Response.json([{ ShortName: "ja-JP-NanamiNeural" }, { ShortName: "ja-JP-KeitaNeural" }]);
        if (url.endsWith("/speakers")) {
          if (init.redirect === "follow" && ++speakerFetches === 1) throw new Error("offline");
          return Response.json([
            { name: "四国めたん", speaker_uuid: "metan", styles: [{ id: 0, name: "ノーマル", type: "streaming_talk" }, { id: 2, name: "あまあま", type: "streaming_talk" }] },
            { name: "ずんだもん", speaker_uuid: "zundamon", styles: [{ id: 3, name: "ノーマル", type: "streaming_talk" }] },
          ]);
        }
        if (url.includes("/audio_query?")) {
          if (!url.endsWith("&speaker=0")) throw new Error("Wrong preview speaker");
          return Response.json({ speedScale: 1 });
        }
        if (url.includes("/synthesis?")) {
          if (JSON.parse(init.body).speedScale !== 1.2) throw new Error("Wrong preview speed");
          return new Response(wav);
        }
        if (url === "https://japaneast.tts.speech.microsoft.com/cognitiveservices/v1") {
          if (init.headers["Ocp-Apim-Subscription-Key"] !== process.env.VOCAB_HELPER_AZURE_SPEECH_KEY) throw new Error("Wrong Azure key");
          if (!init.body.includes('name="ja-JP-NanamiNeural"')) throw new Error("Wrong Azure voice");
          return new Response(wav);
        }
        throw new Error("Unexpected request");
      };
      const statusStore = new TtsEngineStatusStore(store, { platform: "win32" });
      const makeRouter = () => new TtsRouter(${editEngineConfig} ? createTtsProviderCatalog(store.preferences, "win32") : [
        ...engines, { id: "null", label: "Disabled", provider: new NullTtsProvider() },
      ], saved.enabled ? saved.providerId : "null");
      let router = makeRouter();
      let invalidateVoicevox = false;
      let reads = 0;
      const fixtureStatus = ({ id, state }) => ({
        state: invalidateVoicevox && id === "voicevox-ja" ? "not-configured" : state,
        hints: state === "not-configured" || (invalidateVoicevox && id === "voicevox-ja") ? ["Press C to configure."] : undefined,
        summary: state, fingerprint: id,
      });
      const fixture = {
        subscribe: () => () => {}, getRevision: () => 0, selectionNotice: () => undefined, recheck: async () => {},
        getOptions: () => [engines[1], engines[0], engines[2]].map(option => ({ ...option, status: fixtureStatus(option), rechecking: false })),
        read: (id) => {
          if (${invalidOnSave} && id === "voicevox-ja" && ++reads > 1) invalidateVoicevox = true;
          const engine = engines.find(option => option.id === id);
          return engine && { status: fixtureStatus(engine), rechecking: false };
        },
      };
      function App() {
        const [open, setOpen] = useState(true);
        const [active, setActive] = useState(router.selectedProviderId);
        return React.createElement(Box, { flexDirection: "column" },
          React.createElement(Text, null, "Active TTS: " + active),
          open ? React.createElement(SettingsScreen, {
            workbook: backend.getWorkbook(${workbook.id}), backend,
            ttsStatus: ${editEngineConfig} ? statusStore : fixture, savedTtsSettings: saved,
            onTtsSettingsSaved: ({ enabled, providerId }) => setActive(router.setSelectedProviderId(enabled ? providerId : "null")),
            ttsEngineEditing: ${editEngineConfig} ? {
              store,
              onSaved: (engine) => {
                router.stop(); router = makeRouter(); setActive(router.selectedProviderId);
                void statusStore.recheck(providerIdForEditor(engine));
              },
              createPreview: (engine, draft) => createTtsVoicePreview(engine, draft, { async play() {}, stop() {} }, statusStore),
            } : undefined,
            onCancel: () => setOpen(false), onQuit: () => process.exit(0),
          }) : React.createElement(Text, null, "Settings closed"));
      }
      render(React.createElement(App));
    ` : `
      if (${useLinuxTts}) {
        const { appendFileSync } = await import("node:fs");
        Object.defineProperty(process, "platform", { value: "linux" });
        const fetchOriginal = globalThis.fetch;
        globalThis.fetch = async (url, init) => {
          if (new URL(url).protocol === "data:") return fetchOriginal(url, init);
          const path = new URL(url).pathname;
          appendFileSync(${JSON.stringify(requestLog)}, path + "\\n");
          if (path === "/version") return Response.json("0.24.0");
          if (path === "/speakers") return Response.json([{ name: "Character", styles: [{ name: "Normal", id: 0 }] }]);
          throw new Error("Unexpected TTS request");
        };
      }
      await import(${JSON.stringify(new URL("../../src/index.tsx", import.meta.url).href)});
    `}
  `;
  let output = "", stderr = "", rendered = "";
  function launch() {
    output = ""; stderr = ""; rendered = "";
    const processHandle = spawn(process.execPath, ["--import", "tsx", "--input-type=module", "-e", script], {
      env: { ...process.env, ...(useLinuxTts ? { XDG_CONFIG_HOME: directory, VOCAB_HELPER_AZURE_SPEECH_KEY: "test-key" } : {}), ...(editEngineConfig ? {
        VOCAB_HELPER_VOICEVOX_ENDPOINT: "http://127.0.0.1:50023", VOCAB_HELPER_VOICEVOX_SPEAKER: "3",
        VOCAB_HELPER_AZURE_SPEECH_REGION: "eastus", VOCAB_HELPER_AZURE_SPEECH_VOICE: "ja-JP-AoiNeural",
        VOCAB_HELPER_AZURE_SPEECH_KEY: width === 80 ? "secret-not-for-terminal-output" : "",
      } : {}), VOCAB_HELPER_DB_PATH: path, FORCE_COLOR: "3", TERM: "xterm-256color", CI: "false", NODE_NO_WARNINGS: "1" },
      stdio: ["pipe", "pipe", "pipe"],
    });
    processHandle.stdout.setEncoding("utf8").on("data", (chunk: string) => { output += chunk; });
    processHandle.stderr.setEncoding("utf8").on("data", (chunk: string) => { stderr += chunk; });
    return processHandle;
  }
  let child = launch();
  async function frame(expected?: RegExp): Promise<string> {
    const deadline = Date.now() + 5000;
    while (expected && !expected.test(plain(output))) {
      assert.equal(child.exitCode, null, stderr);
      if (Date.now() > deadline) assert.fail(`Missing ${expected}: ${plain(output)}\nPrevious frame: ${plain(rendered)}\n${stderr.slice(-2500)}`);
      await delay(20);
    }
    await delay(100);
    if (output) {
      const start = Math.max(output.lastIndexOf("\x1b[G"), output.lastIndexOf("\x1b[H"));
      rendered = output.slice(start < 0 ? 0 : start + 3);
    }
    return rendered;
  }
  async function press(input: string, expected?: RegExp): Promise<string> {
    output = ""; child.stdin.write(input); return frame(expected);
  }
  /** Esc returns to the tabs first, then leaves Settings. */
  async function leave(expected: RegExp): Promise<string> {
    if (!/←\/→ tabs/.test(plain(rendered))) await press(esc, /←\/→ tabs/);
    return press(esc, expected);
  }
  async function open(): Promise<string> {
    if (ttsOptions) return frame(/General +Attributes/);
    await frame(/Selected: Settings keyboard test/);
    await press("\r", /Page 1\/1/);
    await press("/setting", /\/setting/);
    return press("\r", /General +Attributes/);
  }
  function read<T>(fn: (repository: VocabularyRepository) => T): T {
    const repository = new VocabularyRepository(path);
    try { return fn(repository); } finally { repository.close(); }
  }
  async function stop() {
    if (child.exitCode === null && child.signalCode === null) { const closed = once(child, "close"); child.kill(); await closed; }
    assert.equal(plain(stderr), "");
  }
  return { frame, press, leave, open, read, workbook, entry, file, directory, async restart() { await stop(); child = launch(); }, async close() {
    try { await stop(); } finally { rmSync(directory, { recursive: true, force: true }); }
  } };
}

function selectedTab(rendered: string, label: string, focused: boolean): void {
  const lines = rendered.split("\n");
  const line = lines[lines.findIndex((line) => /^─+$/.test(plain(line))) - 1];
  assert.ok(line, "Missing settings navigation row");
  const text = label.replace("*", "\\*");
  assert.match(line, new RegExp(`\\x1b\\[7m(?:\\x1b\\[[\\d;]*m)* ${text} (?:\\x1b\\[[\\d;]*m)*\\x1b\\[27m`));
  assert.match(line, new RegExp(`\\x1b\\[${focused ? "38;2;197;168;255" : "37"}m(?:\\x1b\\[[\\d;]*m)* ${text} `));
  assert.equal((line.match(/\x1b\[7m/g) ?? []).length, 1);
}

test("settings tabs retain drafts, validate together and save all sections", { timeout: 60_000 }, async () => {
  const a = await app(80);
  try {
    let rendered = await a.open();
    assert.match(plain(rendered), /Settings - Settings keyboard test[^\n]*\n General +Attributes +Tags +Import +Appearance +TTS *\n─+/);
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
    rendered = await a.press(up, /←\/→ tabs/);
    selectedTab(rendered, "Attributes*", true);
    rendered = await a.press(right, /Organize tags/);
    assert.match(plain(rendered), /^ {4}Topic +● shown +20 tags/m);
    await a.press(down, /> +Topic/);
    await a.press(" ", /Topic +○ hidden/);
    // Long tag lists scroll within the available screen.
    for (let i = 0; i < 21; i++) {
      rendered = await a.press(down, i < 20 ? new RegExp(`> +Tag ${String(i).padStart(2, "0")}`) : /> +\+ Add tag type/);
    }
    assert.ok(plain(rendered).trimEnd().split("\n").length < 24);
    rendered = await a.press(down);
    assert.match(plain(rendered), /> +\+ Add tag type/);
    for (let i = 19; i >= 0; i--) await a.press(up, new RegExp(`> +Tag ${String(i).padStart(2, "0")}`));
    await a.press(up, /> +Topic/);
    rendered = await a.press(up, /←\/→ tabs/);
    selectedTab(rendered, "Tags*", true);
    await a.press(left, /Fields that every word/);
    assert.match(plain(await a.press(down, /> +Word/)), /Meaning +○ hidden/);
    await a.press(up, /←\/→ tabs/); await a.press(left, /Daily goal/);
    await a.press(down, /> Daily goal/); await a.press("\r", /Enter keep edit/); await a.press("0", /Daily goal +0/);
    rendered = await a.press("\r", /positive whole number/); // Rejected while still editing.
    assert.match(plain(rendered), /Enter keep edit/);
    await a.press("\x15"); await a.press("23", /Daily goal +23/);
    selectedTab(await a.press(left), "General", false); // Text cursor navigation keeps focus and section.
    await a.press("\r", /Daily goal \* +23 words per day/);
    assert.equal(a.read((r) => r.getWorkbook(a.workbook.id)?.dailyGoal), null);
    await a.press(up, /←\/→ tabs/); await a.press(left, /Text-to-speech/); await a.press(left, /Tier colors/);
    await a.press(down, /> Tier colors/); await a.press(" ", /> Tier colors \* +‹ Off ›/);
    assert.equal(a.read((r) => r.getTierColorsEnabled()), true); // Appearance is staged like every other section.
    await a.press(up, /←\/→ tabs/); await a.press(left, /Default import file/);
    await a.press(down, /> Source/); await a.press(" ", /> Source \* +‹ Paste ›/); await a.press(down); await a.press("\r", /Enter keep edit/); await a.press("missing-settings-file.txt"); await a.press("\r", /import file \* missing-settings-file/);
    await a.leave(/Unsaved settings changes/);
    await a.press("\r", /Could not|ENOENT|Cannot|Unable/);
    selectedTab(await a.press(left), "Import*", false);
    assert.equal(a.read((r) => r.getWorkbook(a.workbook.id)?.meaningAttributes[0].visible), true); // Nothing was written.
    await a.press("\r", /Enter keep edit/); await a.press("\x15"); await a.press(a.file); await a.press("\r", /Enter edit/);
    await a.press(down, /> Test data/); await a.press(" ", /> Test data \* +‹ Reset ›/); await a.press(up); await a.press(up, /> Source/);
    await a.press(up, /←\/→ tabs/); await a.press(right, /Tier colors/); await a.press(right, /Text-to-speech/);
    await a.press(down, /> Text-to-speech/); await a.press(left, /‹ Disabled ›/);
    await a.press(up, /←\/→ tabs/); await a.press(right, /Daily goal/);
    assert.match(plain(await a.press(down)), /Daily goal \* +23/);
    await a.leave(/Unsaved settings changes/);
    await a.press(down); await a.press(down); await a.press("\r", /Daily goal \* +23/); // continue
    rendered = await a.leave(/Unsaved settings changes/);
    assert.match(plain(rendered), /Changed: General, Attributes, Tags, Import, Appearance, TTS/);
    await a.press("\r", /Page 1\/1/);
    a.read((r) => {
      const saved = r.getWorkbook(a.workbook.id)!;
      assert.equal(saved.dailyGoal, 23);
      assert.equal(saved.importFilePath, a.file);
      assert.deepEqual(saved.importDefaults, { source: "paste", preserveTestData: false });
      assert.equal(saved.meaningAttributes[0].visible, false);
      assert.equal(r.listTagTypes(saved.id)[0].visible, false);
      assert.equal(r.getTierColorsEnabled(), false);
      assert.deepEqual(r.getTtsSettings(), { enabled: false, providerId: "windows-sapi-ja" });
    });
  } finally { await a.close(); }
});

test("Ctrl+S saves every changed section in place", { timeout: 30_000 }, async () => {
  const a = await app(80);
  try {
    await a.open();
    await a.press("\x13", /No changes to save/);
    await a.press(down, /> Daily goal/); await a.press("\r", /Enter keep edit/); await a.press("8", /Daily goal +8/);
    await a.press("\x13", /Press Enter to keep this edit/);
    await a.press("\r", /8 words per day/);
    await a.press(up, /←\/→ tabs/); await a.press(right, /Fields that every word/);
    await a.press(down, /> +Word/); const meanings = await a.press(down, /> +Meaning/);
    assert.match(plain(meanings), /Meanings {2}1 of 5/);
    const adding = plain(await a.press("a", /New meaning: type a name/));
    assert.match(adding, /Meanings {2}2 of 5/);
    assert.match(adding, /^ {2}> +○ hidden +new *$/m);
    assert.doesNotMatch(adding, /\+ Add meaning/);
    await a.press("apid", /> apid +○ hidden +new/); // Shortcut letters are typed as text.
    for (let i = 0; i < 3; i++) await a.press("\x7f");
    const typed = await a.press("pt", /> apt +○ hidden/);
    assert.match(settingsRow(typed, "> apt"), /\x1b\[48;2;180;160;255m/);
    assert.match(settingsRow(typed, "> apt"), /\x1b\[48;2;255;255;255m\x1b\[30m \x1b/); // White block caret.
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
    assert.match(settingsRow(confirming, "> Note"), /\x1b\[38;2;255;138;128m/);
    assert.match(plain(confirming), /^ {2}Y delete \| Esc cancel/m);
    confirming = await a.press(esc, /Note: your own field/);
    assert.match(settingsRow(confirming, "> Note"), /\x1b\[38;2;180;160;255m/);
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

test("/tag opens the Tags section, where tags can be added, renamed and removed", { timeout: 30_000 }, async () => {
  const a = await app(80);
  try {
    await a.frame(/Selected: Settings keyboard test/); await a.press("\r", /Page 1\/1/);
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
    await a.frame(/Selected: Preset test/); await a.press("\r", /Page 1\/1/);
    await a.press("/setting", /\/setting/); await a.press("\r", /General +Attributes/); await a.press(right, /Fields that every word/);
    for (let i = 0; i < 5; i++) await a.press(down);
    await a.frame(/> Example Sentence 1 +○ hidden/);
    const inactive = plain(await a.press("i", /Example Sentence 1: inactive\. Its text is kept, and comes back when you activate it\./));
    assert.match(inactive, /> Example Sentence 1 +- +inactive/);
    assert.match(inactive, /↑↓ select \| I activate \|/);
    await a.press(" ", /Press I to activate this attribute/);
    await a.press("i", /> Example Sentence 1 +○ hidden/);
    await a.leave(/Page 1\/1/); // Reverting leaves nothing to save.
  } finally { await a.close(); }
});

test("tier-colored selection highlights each row in its own color once saved", { timeout: 30_000 }, async () => {
  const a = await app(80);
  const bar = (rendered: string) => {
    const row = rendered.split("\n").find((line) => line.includes("\x1b[7m") && /^\|#\d+ /.test(plain(line)));
    assert.ok(row, `No selected row: ${plain(rendered)}`);
    return row;
  };
  try {
    a.read((r) => {
      const mixed = r.addEntry(a.workbook.id, "mixed", "sometimes right");
      r.completePracticeSession(a.workbook.id, [{ entryId: mixed.id, answers: [false, true] }], "2020-01-01");
      assert.equal(r.getEntry(mixed.id)?.tier, "yellow");
    });
    await a.frame(/Selected: Settings keyboard test/); await a.press("\r", /Page 1\/1/);
    await a.press(up); assert.doesNotMatch(bar(await a.press(up)), /\x1b\[[34]8;2;/); // White by default.
    await a.press("/", /> \//); await a.press("setting", /\/setting/); await a.press("\r", /General +Attributes/);
    await a.press(left, /Text-to-speech/); await a.press(left, /Tier colors/);
    await a.press(down, /> Tier colors/); await a.press(down, /> Tier-colored selection +‹ Off ›/);
    await a.press(" ", /> Tier-colored selection \* +‹ On ›/);
    await a.press("\x13", /Saved\./);
    assert.equal(a.read((r) => r.getTierSelectionEnabled()), true);
    await a.leave(/Page 1\/1/);
    await a.press(up);
    const yellow = bar(await a.press(up));
    assert.match(plain(yellow), /mixed/);
    assert.match(yellow, /38;2;229;198;95m/); assert.match(yellow, /48;2;12;12;12m/);
    const gray = bar(await a.press(up));
    assert.match(plain(gray), /atom.*\[Tag 00\]/);
    assert.match(gray, /38;2;119;119;119m/); assert.doesNotMatch(gray, /38;2;95;215;215m/);
    a.read((r) => r.setTierColorsEnabled(false)); // Without tier colors the text is white, so the bar is too.
    await a.restart();
    await a.frame(/Selected: Settings keyboard test/); await a.press("\r", /Page 1\/1/);
    await a.press(up); assert.doesNotMatch(bar(await a.press(up)), /\x1b\[[34]8;2;/);
  } finally { await a.close(); }
});

test("narrow settings retain the selected tab and discard every draft", { timeout: 30_000 }, async () => {
  const a = await app(40);
  try {
    let rendered = await a.open();
    selectedTab(rendered, "General", true);
    selectedTab(await a.press(down, /> Daily goal/), "General", false);
    await a.press("\r", /Enter keep/); await a.press("8", /Daily goal +8/); await a.press("\r", /8 words per day/);
    await a.press(up, /←\/→ tabs/); await a.press(left, /Text-to-speech/); await a.press(left, /Tier colors/);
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
    await a.press(down, /> Daily goal/); await a.press("\r", /Enter keep/); await a.press("8"); await a.press("\r", /8 words per day/);
    rendered = await a.press("\x13", /Saved\./);
    selectedTab(rendered, "General", false);
    assert.equal(a.read((r) => r.getWorkbook(a.workbook.id)?.dailyGoal), 8);
    await a.press("\r", /Enter keep/); await a.press("\x15"); await a.press("\r", /No goal/); await a.press("\x13", /Saved\./);
    assert.equal(a.read((r) => r.getWorkbook(a.workbook.id)?.dailyGoal), null);
    await a.leave(/Page 1\/1/);
  } finally { await a.close(); }
});

const testTtsOptions: readonly TestEngine[] = [
  { id: "windows-sapi-ja", label: "Windows Japanese SAPI", modelName: "Windows SAPI", hosting: "local", state: "ready" },
  { id: "voicevox-ja", label: "VOICEVOX Japanese", modelName: "VOICEVOX", hosting: "local", state: "unreachable" },
  { id: "azure-speech-ja", label: "Azure Speech Japanese", modelName: "Azure Speech", hosting: "cloud", state: "not-configured" },
];

async function openTts(a: Awaited<ReturnType<typeof app>>): Promise<string> {
  await a.open();
  return a.press(left, /Text-to-speech/);
}

function settingsRow(rendered: string, label: string): string {
  const row = rendered.split("\n").find((line) => plain(line).includes(label));
  assert.ok(row, `Missing settings row ${label}`);
  return row;
}

function assertTtsFocus(rendered: string, label: string, color: string, width: number): void {
  const row = settingsRow(rendered, label);
  assert.match(row, /^\x1b\[7m/);
  assert.ok(row.includes(`\x1b[38;2;${color}m`));
  assert.equal((row.match(/\x1b\[27m/g) ?? []).length, 1);
  assert.equal(displayWidth(plain(row)), width);
}

function ttsDetails(rendered: string): string[] {
  const lines = plain(rendered).split("\n");
  const lastEngine = lines.findIndex((line) => line.includes("Azure Speech"));
  const footer = lines.findIndex((line) => /^ {2}\S.* \| Esc/.test(line));
  assert.ok(lastEngine >= 0 && footer > lastEngine);
  return lines.slice(lastEngine + 1, footer).map((line) => line.trim());
}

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
    assertTtsFocus(rendered, "VOICEVOX", "58;150;221", 64);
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
    assert.match(plain(rendered), /Text-to-speech\s+‹ Enabled ›\s+ENGINE\s+Model\s+Status\s+Voice\s+Hosting\s+VOICEVOX\s+✗ unreachable\s+—\s+local\s+Windows SAPI in use\s+● ready\s+automatic\s+local\s+Azure Speech\s+○ not configured\s+—\s+cloud/);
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
    assertTtsFocus(rendered, "Text-to-speech", "180;160;255", 80);
    assert.doesNotMatch(settingsRow(rendered, "Windows SAPI"), /\x1b\[7m/);
    assert.deepEqual(ttsDetails(rendered), ["", ""]);
    rendered = await a.press(down, /> +VOICEVOX/);
    assertTtsFocus(rendered, "VOICEVOX", "197;15;31", 80);
    assert.doesNotMatch(settingsRow(rendered, "VOICEVOX"), /\x1b\[1m/);
    assert.doesNotMatch(settingsRow(rendered, "Text-to-speech"), /\x1b\[7m/);
    assert.match(plain(settingsRow(rendered, "Windows SAPI")), /Windows SAPI in use/);
    assert.deepEqual(ttsDetails(rendered), ["", "✗ unreachable", ""]);
    assert.match(plain(rendered), /Enter use/);
    rendered = await a.press(down, /> {3}Windows SAPI in use/);
    assertTtsFocus(rendered, "Windows SAPI", "22;198;12", 80);
    assert.match(settingsRow(rendered, "Windows SAPI"), /\x1b\[1mWindows SAPI\x1b\[22m in use/);
    assert.doesNotMatch(settingsRow(rendered, "Windows SAPI"), /\x1b\[38;2;197;168;255m/);
    assert.deepEqual(ttsDetails(rendered), ["", "● ready", ""]);
    await a.press(down, /> +Azure Speech/);
    rendered = await a.press(down);
    const row = settingsRow(rendered, "Azure Speech");
    assert.match(plain(row), /> +Azure Speech/);
    assertTtsFocus(rendered, "Azure Speech", "118;118;118", 80);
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
      assert.doesNotMatch(row, /\x1b\[7m/);
    }
    assert.match(plain(rendered), /Windows SAPI in use/);
    assert.match(plain(await a.press(down)), /> Text-to-speech/);
    await a.press(up, /←\/→ tabs/);
    await a.press(right, /Daily goal/); await a.press(down, /> Daily goal/);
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
    await a.press(up); await a.press(up, /←\/→ tabs/);
    await a.press(right, /Daily goal/); await a.press(down, /> Daily goal/);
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
    assertTtsFocus(rendered, "Windows SAPI", "22;198;12", 40);
    assert.match(plain(rendered), /↑↓ \| Enter use \| R recheck \| Esc/);
    await a.press("\r");
    await a.press(up, /> +VOICEVOX/);
    await a.press(up, /> Text-to-speech/);
    selectedTab(await a.press(up, /←\/→ tabs/), "TTS", true);
    rendered = await a.leave(/Settings closed/);
    assert.doesNotMatch(plain(rendered), /Unsaved settings changes/);
    assert.deepEqual(a.read((r) => r.getTtsSettings()), { enabled: true, providerId: "windows-sapi-ja" });
  } finally { await a.close(); }
});

test("VOICEVOX and Azure can be configured, tested, saved and rechecked", { timeout: 30_000 }, async () => {
  const a = await app(80, testTtsOptions, false, true);
  try {
    await openTts(a);
    await a.press(down, /> Text-to-speech/);
    const focused = await a.press(down, /> +VOICEVOX\s+○ not configured/);
    assert.match(plain(focused), /C configure/);
    const opened = await a.press("c", /Endpoint\s+http:\/\/127\.0\.0\.1:50021/);
    assert.match(plain(opened), /VOICEVOX settings +○ not in use/);
    assert.doesNotMatch(settingsRow(opened, "Endpoint"), /\x1b\[7m/);
    await a.press("\r", /Enter stage/);
    await a.press("\x15");
    await a.press("http://127.0.0.1:50022/", /Endpoint\s+http:\/\/127\.0\.0\.1:50022\//);
    await a.press("\r", /Endpoint \*\s+http:\/\/127\.0\.0\.1:50022/);
    await a.press(down, /> Voice/);
    await a.press("\r", /Enter retry/);
    await a.press("\r", /VOICE · choose character +\(1\/2\)/);
    await a.press(down, /> ずんだもん/);
    await a.press(up, /> 四国めたん/);
    await a.press("\r", /VOICE · choose style +\(1\/2\)/);
    await a.press(esc, /VOICE · choose character +\(1\/2\)/);
    await a.press("\r", /VOICE · choose style/);
    await a.press(down, /> あまあま/);
    await a.press(up, /> ノーマル/);
    await a.press("\r", /四国めたん › ノーマル/);
    await a.press(down, /> Speed/);
    await a.press(right, /1\.1×/);
    await a.press(right, /1\.2×/);
    await a.press(down, /> Test voice +▶ play sample/);
    await a.press("\r", /Test finished/);
    assert.equal(existsSync(join(a.directory, "tts-voicevox.json")), false);
    const checking = await a.press(esc, /> +VOICEVOX\s+… checking/);
    assertTtsFocus(checking, "VOICEVOX", "118;118;118", 80);
    const ready = await a.frame(/> +VOICEVOX\s+● ready/);
    const footerRow = (frame: string) => plain(frame).split("\n").findIndex((line) => /^ {2}\S.* \| Esc/.test(line));
    assert.ok(footerRow(ready) >= 0);
    assert.equal(footerRow(checking), footerRow(ready));
    const requests = () => readFileSync(join(a.directory, "requests.log"), "utf8").trim().split("\n");
    assert.equal(requests().filter((path) => path === "/version").length, 1);
    const rechecking = await a.press("r", /checked just now/);
    assert.match(plain(rechecking), /R recheck/);
    assert.match(settingsRow(rechecking, "VOICEVOX"), /\x1b\[2m/);
    assert.equal(footerRow(rechecking), footerRow(ready));
    await delay(350);
    assert.equal(requests().filter((path) => path === "/version").length, 2);
    const selected = await a.press("\r", /\(VOICEVOX pending save\)/);
    assert.match(plain(selected), /VOICEVOX +● ready +四国めたん.*… · 1\.2× +local/);
    const stagedSelection = await a.press("c", /VOICEVOX settings +○ not in use/);
    assert.doesNotMatch(plain(stagedSelection), /modified/);
    await a.press(down, /> Voice/);
    await a.press(down, /> Speed/);
    await a.press(right, /Speed \*\s+‹ 1\.3×/);
    const reverted = await a.press(left, /> Speed\s+‹ 1\.2×/);
    assert.doesNotMatch(plain(reverted), /modified/);
    await a.press(esc, /> {3}VOICEVOX/);
    assert.equal(requests().filter((path) => path === "/version").length, 2);
    await a.leave(/Unsaved settings changes/);
    await a.press(down, /> Discard changes/);
    await a.press("\r", /Settings closed/);
    assert.deepEqual(a.read((repository) => repository.getTtsSettings()), { enabled: true, providerId: "windows-sapi-ja" });
    const saved = JSON.parse(readFileSync(join(a.directory, "tts-voicevox.json"), "utf8"));
    assert.deepEqual(saved, {
      endpoint: "http://127.0.0.1:50022", speed: 1.2,
      voice: { endpoint: "http://127.0.0.1:50022", character: "四国めたん", style: "ノーマル", styleId: 0, speakerUuid: "metan" },
    });
    await a.restart();
    await openTts(a);
    await a.press(down, /> Text-to-speech/);
    await a.press(down, /> +VOICEVOX\s+◐ Unchecked/);
    await a.press("c", /四国めたん › ノーマル/);
    await a.press("\x12", /Endpoint \*\s+http:\/\/127\.0\.0\.1:50021/);
    await a.press(down, /Choose voice…/);
    await a.press(down, /> Speed/);
    await a.press("\x12", /1\.0×/);
    await a.press(down, /> Test voice/);
    await a.press("\r", /Choose a voice first\./);
    await a.press("\x04", /Discard engine changes/);
    await a.press(esc, /VOICEVOX settings · modified/);
    await a.press("\x04", /Discard engine changes/);
    await a.press("\r", /Text-to-speech/);
    assert.equal(requests().filter((path) => path === "/version").length, 2);
    assert.deepEqual(JSON.parse(readFileSync(join(a.directory, "tts-voicevox.json"), "utf8")), saved);
    await a.press(down, /> {3}Windows SAPI in use/);
    await a.press(down, /> +Azure Speech/);
    const azure = await a.press("c", /Key\s+● set in environment/);
    assert.doesNotMatch(plain(azure), /secret-not-for-terminal-output/);
    await a.press("\r", /Enter stage/);
    await a.press("japaneast", /Region\s+japaneast/);
    await a.press("\r", /Region \*\s+japaneast/);
    await a.press(down, /> Voice\s+ja-JP-NanamiNeural/);
    await a.press(down, /> Test voice/);
    const tested = await a.press("\r", /Test finished/);
    assert.doesNotMatch(plain(tested), /secret-not-for-terminal-output/);
    await a.press(esc, /> +Azure Speech\s+● ready/);
    const azureChecks = () => requests().filter((path) => path === "/cognitiveservices/voices/list").length;
    assert.equal(azureChecks(), 1);
    await a.press("r", /checked just now/);
    assert.equal(azureChecks(), 2);
    await a.press("c", /Azure Speech settings/);
    await a.press(down, /> Voice/);
    await a.press("\x12");
    assert.equal(azureChecks(), 2);
    await a.press(esc, /Azure Speech\s+● ready/);
    assert.equal(azureChecks(), 2);
    const azureFile = join(a.directory, "tts-azure.json");
    await a.press("c", /Azure Speech settings/);
    await a.press(down, /> Voice/);
    await a.press("\r", /Enter stage/);
    await a.press("\x15");
    await a.press("ja-JP-KeitaNeural", /Voice\s+ja-JP-KeitaNeural/);
    await a.press("\r", /Voice \*\s+ja-JP-KeitaNeural/);
    await a.press(esc, /Azure Speech\s+● ready\s+ja-JP-KeitaNeural/);
    assert.equal(azureChecks(), 3);
    await a.press("c", /Azure Speech settings/);
    await a.press(down, /> Voice/);
    await a.press("\x12", /Voice \*\s+ja-JP-NanamiNeural/);
    assert.equal(azureChecks(), 3);
    await a.press(esc, /Azure Speech\s+● ready\s+ja-JP-NanamiNeural/);
    assert.equal(azureChecks(), 4);
    assert.deepEqual(JSON.parse(readFileSync(azureFile, "utf8")), { region: "japaneast" });
  } finally { await a.close(); }
});

test("Azure preferences can be saved without a key at 40 columns", { timeout: 30_000 }, async () => {
  const a = await app(40, testTtsOptions, false, true);
  try {
    await openTts(a);
    await a.press(down);
    await a.press(down);
    await a.press(down);
    await a.press(down, /> +Azure Speech\s+○ not configured/);
    const opened = await a.press("c", /VOCAB_HELPER_AZURE_SPEECH_KEY/);
    assert.match(plain(opened), /> Region *$/m);
    assert.match(plain(opened), /Key +○ not set/);
    assert.match(plain(opened), /▷ set the key to test/);
    await a.press("\r", /Enter stage/);
    await a.press("bad.region", /Region\s+bad\.region/);
    await a.press("\r", /Region \*\s+bad\.region/);
    await a.press(esc, /Enter an Azure region/);
    const file = join(a.directory, "tts-azure.json");
    assert.equal(existsSync(file), false);
    await a.press("\r", /Enter stage/);
    await a.press("\x15");
    await a.press("japaneast", /Region.*japaneast/);
    await a.press("\r", /Region \*\s+japaneast/);
    await a.press(down, /> Voice\s+ja-JP-NanamiNeural/);
    await a.press("\r", /Enter stage/);
    await a.press("\x15");
    await a.press("temporary", /Voice\s+temporary/);
    await a.press(esc, /Voice\s+ja-JP-NanamiNeural/);
    await a.press("\r", /Enter stage/);
    await a.press("\x15");
    await a.press("ja-JP-KeitaNeural", /Voice\s+ja-JP-KeitaNeural/);
    await a.press("\r", /Voice \*\s+ja-JP-KeitaNeural/);
    mkdirSync(file);
    await a.press(esc, /Could not save engine settings/);
    rmdirSync(file);
    await a.press(esc, /Saved\./);
    assert.deepEqual(JSON.parse(readFileSync(file, "utf8")), { region: "japaneast", voice: "ja-JP-KeitaNeural" });
    await a.press("c", /Voice\s+ja-JP-KeitaNeural/);
    await a.press("\x12", /> Region \* *$/m);
    await a.press(down, /> Voice/);
    await a.press("\x12", /Voice \*\s+ja-JP-NanamiNeural/);
    await a.press(esc, /Saved\./);
    assert.deepEqual(JSON.parse(readFileSync(file, "utf8")), {});
    assert.equal(existsSync(join(a.directory, "requests.log")), false);
    await a.leave(/Settings closed/);
  } finally { await a.close(); }
});

test("combined removal confirmation covers fields and tag assignments and can be cancelled", { timeout: 30_000 }, async () => {
  const a = await app(80);
  try {
    await a.open(); await a.press(right, /Fields that every word/); await a.press(down); await a.press(down); await a.press(down); await a.press(down, /> +Note/);
    await a.press("\x1b[3~", /Delete Note\?/); await a.press("y", /Note will be deleted/);
    await a.press(esc, /←\/→ tabs/); await a.press(right, /Organize tags/); await a.press(down, /> +Topic/);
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
