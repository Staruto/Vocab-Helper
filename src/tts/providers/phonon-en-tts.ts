import { execFile, type ExecFileOptions } from "node:child_process";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { isTtsWave, type TtsAudio, type TtsCacheDescriptor, type TtsSynthesisProvider } from "../tts-audio.js";
import { DEFAULT_PHONON_PROGRAM, DEFAULT_PHONON_VOICE, isEngineLabel } from "../tts-engine-config.js";
import { TtsFailure } from "../tts-requests.js";
import type { TtsProvider, TtsRequest, TtsSessionToken } from "../tts.js";

/** Runs the program and answers what it printed. */
export type RunPhonon = (program: string, args: string[], options: ExecFileOptions) => Promise<string>;

export type PhononTtsOptions = { program?: string; voice?: string; timeoutMs?: number; run?: RunPhonon };

const installHint = "Install it, then set its program in Settings › TTS.";

const runPhonon: RunPhonon = (program, args, options) => new Promise((resolve, reject) => {
  execFile(program, args, { ...options, encoding: "utf8" }, (error, stdout, stderr) => error ? reject(Object.assign(error, { stderr })) : resolve(stdout));
});

/** English speech from Phonon's `ptts` program, which runs once for each text. It loads its model in a tenth of a second. */
export class PhononTtsProvider implements TtsProvider, TtsSynthesisProvider {
  private readonly program: string;
  private readonly voice: string;
  private readonly timeoutMs: number;
  private readonly run: RunPhonon;

  constructor({ program = DEFAULT_PHONON_PROGRAM, voice = DEFAULT_PHONON_VOICE, timeoutMs = 180_000, run = runPhonon }: PhononTtsOptions = {}) {
    this.program = program;
    this.voice = voice;
    // The first text waits until Phonon has downloaded its model and the voice.
    this.timeoutMs = timeoutMs;
    this.run = run;
  }

  supports(languageCode: string): boolean { return /^en(-|$)/i.test(languageCode.trim()); }
  cacheDescriptor(): TtsCacheDescriptor { return { voice: this.voice, model: "phonon-31m-q8", format: "wav" }; }

  /** Speaks a short text, so that the engine is only ready when its model and the voice are there too. */
  async check(signal: AbortSignal): Promise<void> { await this.generate("Hi.", signal); }

  async synthesize(request: TtsRequest, token: TtsSessionToken): Promise<TtsAudio> {
    if (!this.supports(request.languageCode)) throw new Error(`Phonon does not support language ${request.languageCode}.`);
    return { data: await this.generate(request.text, token.signal), format: "wav", mimeType: "audio/wav" };
  }

  async speak(request: TtsRequest, token?: TtsSessionToken): Promise<void> {
    if (!token) throw new Error("Phonon requires the shared TTS session.");
    await this.synthesize(request, token);
  }

  stop(): void { /* cancellation is owned by TtsSessionToken */ }

  private async generate(text: string, signal: AbortSignal): Promise<Buffer> {
    const directory = await mkdtemp(join(tmpdir(), "vocabhelper-phonon-"));
    try {
      const path = join(directory, "speech.wav");
      // A word such as "-able" must not look like an option.
      await callPhonon(this.run, this.program, ["--lang", "en", "--quant", "q8", "--voice", this.voice, "-o", path, "--", text], signal, this.timeoutMs);
      const wav = await readFile(path).catch(() => Buffer.alloc(0));
      if (!isTtsWave(wav)) throw new TtsFailure("response", "Phonon returned invalid WAV audio.");
      return wav;
    } finally {
      await rm(directory, { recursive: true, force: true }).catch(() => undefined);
    }
  }
}

export type PhononVoice = { name: string; description: string };

/** The English voices that Phonon can use. It downloads a voice when it is used for the first time. */
export async function listPhononVoices(program: string, signal: AbortSignal, run: RunPhonon = runPhonon): Promise<PhononVoice[]> {
  const output = await callPhonon(run, program, ["--list-voices"], signal, 30_000);
  const voices = output.split(/\r?\n/).flatMap((line): PhononVoice[] => {
    const [name, language, , description = ""] = line.split("\t");
    return language === "en" && isEngineLabel(name) ? [{ name: name.trim(), description: isEngineLabel(description) && description !== "-" ? description.trim() : "" }] : [];
  });
  if (!voices.length) throw new TtsFailure("response", "Phonon returned no English voices.");
  return voices;
}

async function callPhonon(run: RunPhonon, program: string, args: string[], signal: AbortSignal, timeoutMs: number): Promise<string> {
  const timeout = AbortSignal.timeout(timeoutMs);
  try {
    signal.throwIfAborted();
    return await run(program, args, { signal: AbortSignal.any([signal, timeout]), windowsHide: true });
  } catch (error) {
    if (signal.aborted) throw signal.reason;
    if (timeout.aborted) throw new TtsFailure("engine", "Phonon timed out.");
    const { code, stderr } = error as { code?: unknown; stderr?: unknown };
    if (code === "ENOENT" || code === "EACCES") throw new TtsFailure("config", "Phonon was not found.", undefined, false, installHint);
    const reason = String(stderr ?? "").split(/\r?\n/).map((line) => line.trim()).filter(isEngineLabel).find((line) => /error/i.test(line));
    if (reason && /no voice/i.test(reason)) throw new TtsFailure("voice", "Phonon does not have the selected voice.");
    throw new TtsFailure("engine", reason ? `Phonon failed. ${reason.slice(0, 160)}` : "Phonon failed.");
  }
}
