import { spawn, type SpawnOptions } from "node:child_process";
import type { TtsProvider, TtsRequest, TtsSessionToken } from "./tts.js";

/** The small child-process surface needed by the adapter and its tests. */
export interface TtsProcess {
  once(event: "error", listener: (error: Error) => void): this;
  once(event: "close", listener: (code: number | null, signal: NodeJS.Signals | null) => void): this;
  kill(): boolean;
}

export type TtsProcessRunner = (command: string, args: string[], options: SpawnOptions) => TtsProcess;

export type WindowsJapaneseTtsProviderOptions = {
  platform?: NodeJS.Platform;
  processRunner?: TtsProcessRunner;
  powershellCommand?: string;
};

function encodePowerShellScript(text: string): string {
  const textBase64 = Buffer.from(text, "utf8").toString("base64");
  const script = `$ErrorActionPreference = 'Stop'
$synthesizer = $null
try {
  Add-Type -AssemblyName System.Speech
  $synthesizer = New-Object System.Speech.Synthesis.SpeechSynthesizer
  $voice = $synthesizer.GetInstalledVoices() |
    ForEach-Object { $_.VoiceInfo } |
    Where-Object { $_.Culture.Name -eq 'ja' -or $_.Culture.Name -eq 'ja-JP' } |
    Select-Object -First 1
  if ($null -eq $voice) { throw 'No installed Japanese speech voice was found.' }
  $synthesizer.SelectVoice($voice.Name)
  $text = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String('${textBase64}'))
  $synthesizer.Speak($text)
} finally {
  if ($null -ne $synthesizer) { $synthesizer.Dispose() }
}`;
  return Buffer.from(script, "utf16le").toString("base64");
}

/** Speaks Japanese through the Windows PowerShell SAPI implementation. */
export class WindowsJapaneseTtsProvider implements TtsProvider {
  private readonly platform: NodeJS.Platform;
  private readonly processRunner: TtsProcessRunner;
  private readonly powershellCommand: string;
  private active: { process: TtsProcess; resolve: () => void } | null = null;

  constructor(options: WindowsJapaneseTtsProviderOptions = {}) {
    this.platform = options.platform ?? process.platform;
    this.processRunner = options.processRunner ?? ((command, args, spawnOptions) => spawn(command, args, spawnOptions));
    this.powershellCommand = options.powershellCommand ?? "powershell.exe";
  }

  supports(languageCode: string): boolean {
    return this.platform === "win32" && languageCode === "JP";
  }

  isAvailable(): boolean { return this.platform === "win32"; }

  speak(request: TtsRequest, token?: TtsSessionToken): Promise<void> {
    if (!this.supports(request.languageCode)) {
      return Promise.reject(new Error(`Windows Japanese TTS does not support language ${request.languageCode}.`));
    }
    this.stop();
    const args = ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-EncodedCommand", encodePowerShellScript(request.text)];
    let child: TtsProcess;
    try {
      child = this.processRunner(this.powershellCommand, args, { shell: false, windowsHide: true, stdio: "ignore" });
    } catch (error) {
      return Promise.reject(this.startError(error));
    }
    return new Promise<void>((resolve, reject) => {
      let settled = false;
      const finish = (callback: () => void): void => {
        if (settled) return;
        settled = true;
        if (this.active?.process === child) this.active = null;
        callback();
      };
      const active = { process: child, resolve: () => finish(resolve) };
      this.active = active;
      const onAbort = (): void => { if (token?.signal.aborted) this.stop(); };
      token?.signal.addEventListener("abort", onAbort, { once: true });
      child.once("error", (error) => finish(() => reject(this.startError(error))));
      child.once("close", (code, signal) => {
        if (code === 0) finish(resolve);
        else finish(() => reject(new Error(`Windows Japanese TTS exited unsuccessfully${code === null ? ` (${signal ?? "unknown signal"})` : ` with code ${code}`}.`)));
      });
    });
  }

  stop(): void {
    const active = this.active;
    if (!active) return;
    this.active = null;
    active.resolve();
    active.process.kill();
  }

  private startError(error: unknown): Error {
    const detail = error instanceof Error ? error.message : String(error);
    return new Error(`Could not start Windows Japanese TTS: ${detail}`);
  }
}

