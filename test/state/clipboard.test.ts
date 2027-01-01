import assert from "node:assert/strict";
import test from "node:test";
import { Clipboard } from "../../src/state/clipboard.js";

test("text reaches the Windows clipboard whole, with the line ends that Windows uses", async () => {
  const calls: Array<{ command: string; args: string[]; text: string | undefined }> = [];
  const clipboard = new Clipboard({ platform: "win32", run: async (command, args, { env }) => { calls.push({ command, args, text: env?.VOCABHELPER_COPY }); } });
  await clipboard.write("日本語: 閉める\nNote: \"$env:PATH\" `n 'a'; 100%\r\nType: 動詞");
  assert.equal(calls.length, 1);
  assert.equal(calls[0].command, "powershell.exe");
  assert.equal(calls[0].text, "日本語: 閉める\r\nNote: \"$env:PATH\" `n 'a'; 100%\r\nType: 動詞");
  assert.ok(!calls[0].args.join(" ").includes("閉める")); // The text is never part of the script.
});

test("a clipboard that cannot be used is reported", async () => {
  const failing = new Clipboard({ platform: "win32", run: async () => { throw new Error("exit code 1"); } });
  await assert.rejects(failing.write("x"), /Windows did not take the text/);
  await assert.rejects(new Clipboard({ platform: "linux", run: async () => assert.fail("nothing to run") }).write("x"), /only available on Windows/);
});
