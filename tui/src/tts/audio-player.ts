import { spawn, type SpawnOptions } from "node:child_process";
import { mkdir, rm, writeFile } from "node:fs/promises";
import { randomUUID } from "node:crypto";
import { tmpdir } from "node:os";
import { join } from "node:path";
import type { TtsAudio } from "./tts-audio.js";
import type { TtsSessionToken } from "./tts.js";

export interface AudioPlayer {
  play(audio: TtsAudio, token: TtsSessionToken): Promise<void>;
  stop(): void;
}

export type AudioProcess = {
  once(event: "error", listener: (error: Error) => void): AudioProcess;
  once(event: "close", listener: (code: number | null, signal: NodeJS.Signals | null) => void): AudioProcess;
  kill(): boolean;
};

export type WindowsWavAudioPlayerOptions = {
  platform?: NodeJS.Platform;
  processRunner?: (command: string, args: string[], options: SpawnOptions) => AudioProcess;
  powershellCommand?: string;
};

/** Windows-first WAV playback, injectable for tests and future platform players. */
export class WindowsWavAudioPlayer implements AudioPlayer {
  private readonly platform: NodeJS.Platform;
  private readonly processRunner: NonNullable<WindowsWavAudioPlayerOptions["processRunner"]>;
  private readonly powershellCommand: string;
  private active: { process: AudioProcess; path: string; resolve: () => void } | null = null;

  constructor(options: WindowsWavAudioPlayerOptions = {}) {
    this.platform = options.platform ?? process.platform;
    this.processRunner = options.processRunner ?? ((command, args, spawnOptions) => spawn(command, args, spawnOptions));
    this.powershellCommand = options.powershellCommand ?? "powershell.exe";
  }

  async play(audio: TtsAudio, token: TtsSessionToken): Promise<void> {
    if (this.platform !== "win32") throw new Error("Windows WAV playback is unavailable on this platform.");
    if (token.signal.aborted || !token.isCurrent()) return;
    this.stop();
    const directory = join(tmpdir(), "vocabhelper", "tts-playback");
    const path = join(directory, `${randomUUID()}.wav`);
    await mkdir(directory, { recursive: true });
    await writeFile(path, audio.data);
    if (token.signal.aborted || !token.isCurrent()) { await rm(path, { force: true }); return; }
    const encodedPath = Buffer.from(path, "utf16le").toString("base64");
    const script = `$ErrorActionPreference = 'Stop'
$player = New-Object System.Media.SoundPlayer ([System.Text.Encoding]::Unicode.GetString([System.Convert]::FromBase64String('${encodedPath}')))
try { $player.PlaySync() } finally { $player.Dispose() }`;
    let child: AudioProcess;
    try { child = this.processRunner(this.powershellCommand, ["-NoProfile", "-NonInteractive", "-EncodedCommand", Buffer.from(script, "utf16le").toString("base64")], { shell: false, windowsHide: true, stdio: "ignore" }); }
    catch (error) { await rm(path, { force: true }); throw new Error(`Could not start Windows WAV playback: ${error instanceof Error ? error.message : String(error)}`); }
    return new Promise<void>((resolve, reject) => {
      let settled = false;
      const onAbort = (): void => { if (this.active?.process === child) { this.stop(); } };
      const finish = (callback: () => void): void => {
        if (settled) return;
        settled = true;
        if (this.active?.process === child) this.active = null;
        token.signal.removeEventListener("abort", onAbort);
        void rm(path, { force: true }).catch(() => undefined).then(callback);
      };
      this.active = { process: child, path, resolve: () => finish(resolve) };
      token.signal.addEventListener("abort", onAbort, { once: true });
      child.once("error", (error) => finish(() => reject(new Error(`Windows WAV playback failed: ${error.message}`))));
      child.once("close", (code, signal) => code === 0 || token.signal.aborted ? finish(resolve) : finish(() => reject(new Error(`Windows WAV playback exited unsuccessfully${code === null ? ` (${signal ?? "unknown signal"})` : ` with code ${code}`}.`))));
    });
  }

  stop(): void { const active = this.active; if (!active) return; this.active = null; active.resolve(); active.process.kill(); }
}
