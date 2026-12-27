import { execFile, type ExecFileOptionsWithBufferEncoding } from "node:child_process";
import { isTtsWave, type TtsAudio, type TtsSynthesisProvider } from "../tts-audio.js";
import { TtsFailure } from "../tts-requests.js";
import type { TtsProvider, TtsRequest, TtsSessionToken } from "../tts.js";

type RunPowerShell = (command: string, args: string[], options: ExecFileOptionsWithBufferEncoding) => Promise<Buffer>;

export type WindowsJapaneseTtsProviderOptions = {
  platform?: NodeJS.Platform;
  runPowerShell?: RunPowerShell;
  powershellCommand?: string;
};

const noVoiceExitCode = 20;
const installVoiceHint = "Install a Japanese speech voice in Windows Settings, then press R.";

const runPowerShell: RunPowerShell = (command, args, options) => new Promise((resolve, reject) => {
  execFile(command, args, options, (error, stdout) => error ? reject(error) : resolve(stdout));
});

function encodeScript(text?: string): string {
  const synthesis = text === undefined ? "" : `
  $wave = New-Object System.IO.MemoryStream
  try {
    $synthesizer.SetOutputToWaveStream($wave)
    $text = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String('${Buffer.from(text, "utf8").toString("base64")}'))
    $synthesizer.Speak($text)
    $synthesizer.SetOutputToNull()
    $bytes = $wave.ToArray()
    [Console]::OpenStandardOutput().Write($bytes, 0, $bytes.Length)
  } finally {
    $wave.Dispose()
  }`;
  const script = `$ErrorActionPreference = 'Stop'
$synthesizer = $null
try {
  Add-Type -AssemblyName System.Speech
  $synthesizer = New-Object System.Speech.Synthesis.SpeechSynthesizer
  $voice = $synthesizer.GetInstalledVoices() |
    Where-Object { $_.Enabled -and $_.VoiceInfo.Culture.Name -in 'ja', 'ja-JP' } |
    Select-Object -First 1
  if ($null -eq $voice) { exit ${noVoiceExitCode} }
  $synthesizer.SelectVoice($voice.VoiceInfo.Name)${synthesis}
} finally {
  if ($null -ne $synthesizer) { $synthesizer.Dispose() }
}`;
  return Buffer.from(script, "utf16le").toString("base64");
}

export class WindowsJapaneseTtsProvider implements TtsProvider, TtsSynthesisProvider {
  private readonly platform: NodeJS.Platform;
  private readonly runPowerShell: RunPowerShell;
  private readonly powershellCommand: string;
  readonly cacheAudio = false;

  constructor(options: WindowsJapaneseTtsProviderOptions = {}) {
    this.platform = options.platform ?? process.platform;
    this.runPowerShell = options.runPowerShell ?? runPowerShell;
    this.powershellCommand = options.powershellCommand ?? "powershell.exe";
  }

  supports(languageCode: string): boolean { return this.isAvailable() && languageCode === "JP"; }
  isAvailable(): boolean { return this.platform === "win32"; }

  async check(signal: AbortSignal): Promise<void> { await this.run(signal); }

  async synthesize(request: TtsRequest, token: TtsSessionToken): Promise<TtsAudio> {
    if (!this.supports(request.languageCode)) throw new TtsFailure("config", "Windows SAPI requires Windows and a Japanese vocabulary.");
    const wav = await this.run(token.signal, request.text);
    if (!isTtsWave(wav)) {
      throw new TtsFailure("response", "Windows SAPI returned invalid WAV audio.");
    }
    return { data: wav, format: "wav", mimeType: "audio/wav" };
  }

  async speak(request: TtsRequest, token?: TtsSessionToken): Promise<void> {
    if (!token) throw new Error("Windows SAPI requires the shared TTS session.");
    await this.synthesize(request, token);
  }

  stop(): void { /* cancellation is owned by TtsSessionToken */ }

  private async run(signal: AbortSignal, text?: string): Promise<Buffer> {
    const action = text === undefined ? "voice check" : "synthesis";
    const timeout = AbortSignal.timeout(text === undefined ? 5_000 : 30_000);
    try {
      signal.throwIfAborted();
      return await this.runPowerShell(this.powershellCommand, ["-NoProfile", "-NonInteractive", "-EncodedCommand", encodeScript(text)], {
        encoding: "buffer", signal: AbortSignal.any([signal, timeout]), windowsHide: true, maxBuffer: 32 * 1024 * 1024,
      });
    } catch (error) {
      if (signal.aborted) throw signal.reason;
      if (timeout.aborted) throw new TtsFailure("engine", `Windows SAPI ${action} timed out.`);
      if (error instanceof Error && "code" in error && error.code === noVoiceExitCode) {
        throw new TtsFailure("config", "No enabled Japanese SAPI voice was found.", undefined, false, installVoiceHint);
      }
      throw new TtsFailure("engine", `Windows SAPI ${action} failed.`);
    }
  }
}
