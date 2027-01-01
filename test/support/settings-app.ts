import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { once } from "node:events";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { setTimeout as delay } from "node:timers/promises";
import { stripVTControlCharacters as plain } from "node:util";
import { VocabularyRepository } from "../../src/data/db.js";
import type { TtsEngineStatusStore } from "../../src/tts/tts-status.js";
import { displayWidth } from "../../src/ui/text-layout.js";

export const up = "\x1b[A", down = "\x1b[B", left = "\x1b[D", right = "\x1b[C", esc = "\x1b";

type EngineOption = ReturnType<TtsEngineStatusStore["getOptions"]>[number];
type TestEngine = Pick<EngineOption, "id" | "label" | "modelName" | "hosting" | "language"> & { state: EngineOption["status"]["state"] };

/** Opens Settings on a temporary database, in the real app or with test TTS engines. */
export async function app(width: number, ttsOptions?: readonly TestEngine[], invalidOnSave = false, editEngineConfig = false, useLinuxTts = false) {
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
      if (${editEngineConfig}) {
        // Stands in for Phonon's program, which is only found at the path that the test sets.
        const { default: childProcess } = await import("node:child_process");
        const { syncBuiltinESMExports } = await import("node:module");
        const { writeFileSync } = await import("node:fs");
        childProcess.execFile = (program, args, _options, done) => {
          if (program !== "C:\\\\Tools\\\\ptts.exe") return void done(Object.assign(new Error("spawn"), { code: "ENOENT" }), "", "");
          if (args.includes("--list-voices")) return void done(null, "Harper\\ten\\tid1\\tModern and friendly.\\nMaeve\\ten\\tid2\\tBritish.\\nNoa\\tes\\tid3\\tSpanish.\\n", "");
          writeFileSync(args[args.indexOf("-o") + 1], wav);
          done(null, "", "");
        };
        syncBuiltinESMExports();
      }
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
    if (!/←→ tabs/.test(plain(rendered))) await press(esc, /←→ tabs/);
    return press(esc, expected);
  }
  async function open(): Promise<string> {
    if (ttsOptions) return frame(/General +Attributes/);
    await frame(/> Settings keyboard/); // 40 columns clip the name.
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

export function selectedTab(rendered: string, label: string, focused: boolean): void {
  const lines = rendered.split("\n");
  const line = lines[lines.findIndex((line) => /^─+$/.test(plain(line))) - 1];
  assert.ok(line, "Missing settings navigation row");
  const text = label.replace("*", "\\*");
  assert.match(line, new RegExp(`\\x1b\\[7m(?:\\x1b\\[[\\d;]*m)* ${text} (?:\\x1b\\[[\\d;]*m)*\\x1b\\[27m`));
  assert.match(line, new RegExp(`\\x1b\\[${focused ? "38;2;197;168;255" : "37"}m(?:\\x1b\\[[\\d;]*m)* ${text} `));
  assert.equal((line.match(/\x1b\[7m/g) ?? []).length, 1);
}

export const testTtsOptions: readonly TestEngine[] = [
  { id: "windows-sapi-ja", label: "Windows Japanese SAPI", modelName: "Windows SAPI", hosting: "local", language: "JP", state: "ready" },
  { id: "voicevox-ja", label: "VOICEVOX Japanese", modelName: "VOICEVOX", hosting: "local", language: "JP", state: "unreachable" },
  { id: "azure-speech-ja", label: "Azure Speech Japanese", modelName: "Azure Speech", hosting: "cloud", language: "JP", state: "not-configured" },
];

export async function openTts(a: Awaited<ReturnType<typeof app>>): Promise<string> {
  await a.open();
  return a.press(left, /Text-to-speech/);
}

export function settingsRow(rendered: string, label: string): string {
  const row = rendered.split("\n").find((line) => plain(line).includes(label));
  assert.ok(row, `Missing settings row ${label}`);
  return row;
}

export const SELECTED_ROW = "\x1b[48;2;42;36;64m";

/** The focused row is violet to its end, and shows its status in `color`. */
export function assertTtsFocus(rendered: string, label: string, color: string, width: number): void {
  const row = settingsRow(rendered, label);
  assert.ok(row.includes(SELECTED_ROW));
  assert.ok(row.includes(`\x1b[${color}m`), `Missing color ${color}: ${JSON.stringify(row)}`);
  assert.equal(displayWidth(plain(row)), width);
}

export function ttsDetails(rendered: string): string[] {
  const lines = plain(rendered).split("\n");
  const lastEngine = lines.findIndex((line) => line.includes("Azure Speech"));
  const footer = lines.findIndex((line) => /^ {2}\S.* · Esc/.test(line));
  assert.ok(lastEngine >= 0 && footer > lastEngine);
  return lines.slice(lastEngine + 1, footer).map((line) => line.trim());
}
