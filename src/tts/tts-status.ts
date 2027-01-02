import { createHash } from "node:crypto";
import { AZURE_SPEECH_JA_PROVIDER_ID, PHONON_EN_PROVIDER_ID, WINDOWS_SAPI_JA_PROVIDER_ID, supportedTtsEngines, unsupportedTtsEngineNotice } from "./tts-catalog.js";
import { AZURE_KEY_ENV, effectiveAzure, effectivePhonon, effectiveVoicevox, isVoicevoxEngine, type EnginePreferences, type TtsEngineConfigStore } from "./tts-engine-config.js";
import { classifyTtsFailure, type TtsFailureState } from "./tts-requests.js";
import type { TtsSynthesisOutcome } from "./tts.js";

export type TtsStatusState = "checking" | "configured" | "ready" | TtsFailureState;

export const ttsStatusDisplay: Record<TtsStatusState, { icon: string; label: string }> = {
  checking: { icon: "…", label: "checking" },
  "not-configured": { icon: "○", label: "not configured" },
  configured: { icon: "◐", label: "Unchecked" },
  ready: { icon: "●", label: "ready" },
  unreachable: { icon: "✗", label: "unreachable" },
  rejected: { icon: "✗", label: "rejected" },
  error: { icon: "!", label: "error" },
};

export function checkedAge(checkedAt: number, now = Date.now()): string {
  const seconds = Math.max(0, Math.floor((now - checkedAt) / 1_000));
  if (seconds < 5) return "checked just now";
  if (seconds < 60) return `checked ${seconds}s ago`;
  const minutes = Math.floor(seconds / 60);
  if (minutes < 60) return `checked ${minutes}m ago`;
  const hours = Math.floor(minutes / 60);
  return hours < 24 ? `checked ${hours}h ago` : `checked ${Math.floor(hours / 24)}d ago`;
}

export type TtsStatus = {
  state: TtsStatusState;
  summary: string;
  detail?: string;
  hints?: readonly string[];
  checkedAt?: number;
  fingerprint: string;
};

type Engine = ReturnType<typeof supportedTtsEngines>[number];
type EngineSlot = {
  configuration?: string;
  revision: number;
  pending?: AbortController;
  result?: { order: number; status: TtsStatus };
};

type Options = {
  platform?: NodeJS.Platform;
  fetch?: typeof fetch;
  checkSapi?: (signal: AbortSignal) => Promise<void>;
  checkPhonon?: (signal: AbortSignal) => Promise<void>;
  now?: () => number;
};

export class TtsEngineStatusStore {
  private readonly engines: readonly Engine[];
  private readonly slots = new Map<string, EngineSlot>();
  private readonly listeners = new Set<() => void>();
  private readonly platform: NodeJS.Platform;
  private readonly now: () => number;
  private revision = 0;
  private order = 0;
  private lastKey?: string;

  constructor(private readonly config: Pick<TtsEngineConfigStore, "preferences" | "hasLoadError">, private readonly options: Options = {}) {
    this.platform = options.platform ?? process.platform;
    this.engines = supportedTtsEngines(this.platform);
    this.now = options.now ?? Date.now;
    for (const engine of this.engines) this.slots.set(engine.id, { revision: 0 });
  }

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  };

  getRevision = (): number => this.revision;

  selectionNotice(providerId: string): string | undefined {
    return unsupportedTtsEngineNotice(providerId, this.platform);
  }

  get playbackNotice(): string | undefined {
    return this.platform === "win32" ? undefined : "Audio playback requires Windows.";
  }

  getOptions() {
    return this.engines.map(({ id, label, modelName, hosting, language, automatic, editor }) => {
      const { status, rechecking } = this.read(id)!;
      return { id, label, modelName, hosting, language, automatic, editor, status, rechecking };
    });
  }

  read(id: string): { status: TtsStatus; rechecking: boolean } | undefined {
    const engine = this.engines.find((item) => item.id === id);
    if (!engine) return;
    const { slot, fingerprint, configurationError } = this.resolve(engine);
    if (configurationError) {
      return { status: statusRecord("not-configured", fingerprint, configurationError), rechecking: false };
    }
    if (slot.result) return { status: slot.result.status, rechecking: Boolean(slot.pending) };
    const status = slot.pending
      ? statusRecord("checking", fingerprint)
      : statusRecord("configured", fingerprint, "Setup complete.");
    return { status, rechecking: false };
  }

  /** What an engine would still need with these settings. */
  setupError(id: string, preferences: EnginePreferences): string | undefined {
    const engine = this.engines.find((item) => item.id === id);
    return engine && setupError(engine.create(preferences, this.platform, this.options.fetch));
  }

  checkLocalEngines(): void {
    for (const engine of this.engines) if (engine.hosting === "local") void this.recheck(engine.id);
  }

  async recheck(id: string): Promise<void> {
    const engine = this.engines.find((item) => item.id === id);
    if (!engine) return;
    const { slot, identity, fingerprint, configurationError, provider } = this.resolve(engine);
    slot.pending?.abort();
    slot.pending = undefined;
    if (configurationError) { this.notify(); return; }

    const controller = new AbortController();
    slot.pending = controller;
    const order = ++this.order;
    this.notify();
    try {
      const check = engine.id === WINDOWS_SAPI_JA_PROVIDER_ID ? this.options.checkSapi : engine.id === PHONON_EN_PROVIDER_ID ? this.options.checkPhonon : undefined;
      await (check ? check(controller.signal) : provider.check(controller.signal));
      if (!controller.signal.aborted) this.publish(engine, identity, order, statusRecord("ready", fingerprint));
    } catch (error) {
      if (!controller.signal.aborted) this.publish(engine, identity, order, failureRecord(error, fingerprint));
    } finally {
      if (slot.pending === controller) {
        slot.pending = undefined;
        this.notify();
      } else if (!slot.pending) {
        this.notify();
      }
    }
  }

  observeSynthesis(id: string, preferences?: EnginePreferences): ((outcome: TtsSynthesisOutcome) => void) | undefined {
    const engine = this.engines.find((item) => item.id === id);
    if (!engine) return;
    const { identity, fingerprint, configurationError } = this.resolve(engine);
    if (configurationError || (preferences && fingerprintFor(engine, preferences, Boolean(this.lastKey)) !== fingerprint)) return;

    const order = ++this.order;
    return (outcome) => {
      const status = outcome.ok ? statusRecord("ready", fingerprint) : failureRecord(outcome.error, fingerprint);
      if (this.publish(engine, identity, order, status)) this.notify();
    };
  }

  stop(): void {
    for (const slot of this.slots.values()) {
      slot.pending?.abort();
      slot.pending = undefined;
    }
  }

  private resolve(engine: Engine) {
    const { preferences } = this.config;
    const key = engine.id === AZURE_SPEECH_JA_PROVIDER_ID ? process.env[AZURE_KEY_ENV]?.trim() ?? "" : undefined;
    const keyChanged = key !== undefined && this.lastKey !== key;
    if (keyChanged) this.lastKey = key;
    const provider = engine.create(preferences, this.platform, this.options.fetch);
    const fingerprint = fingerprintFor(engine, preferences, Boolean(key));
    const configurationError = engine.editor && this.config.hasLoadError(engine.editor)
      ? "Could not read saved engine settings."
      : setupError(provider);
    const configuration = JSON.stringify([fingerprint, configurationError]);
    const slot = this.slots.get(engine.id)!;
    if (slot.configuration !== configuration || keyChanged) {
      slot.pending?.abort();
      slot.pending = undefined;
      slot.result = undefined;
      slot.configuration = configuration;
      slot.revision++;
    }
    return { slot, identity: slot.revision, fingerprint, provider, configurationError };
  }

  private publish(engine: Engine, identity: number, order: number, status: TtsStatus): boolean {
    const current = this.resolve(engine);
    if (current.identity !== identity || (current.slot.result && current.slot.result.order > order)) return false;
    current.slot.result = { order, status: { ...status, checkedAt: this.now() } };
    return true;
  }

  private notify(): void {
    this.revision++;
    for (const listener of this.listeners) listener();
  }
}

function setupError(provider: ReturnType<Engine["create"]>): string | undefined {
  return "getConfigurationError" in provider ? provider.getConfigurationError() : undefined;
}

function fingerprintFor({ id, editor }: Engine, preferences: EnginePreferences, keyPresent: boolean): string {
  let fields: readonly unknown[] = [id];
  if (editor && isVoicevoxEngine(editor)) {
    const { endpoint, voice, speaker, speed } = effectiveVoicevox(preferences[editor], editor);
    fields = [id, endpoint, voice?.speakerUuid, speaker, speed];
  } else if (id === PHONON_EN_PROVIDER_ID) {
    const { program, voice } = effectivePhonon(preferences.phonon);
    fields = [id, program, voice];
  } else if (id === AZURE_SPEECH_JA_PROVIDER_ID) {
    const { region, voice } = effectiveAzure(preferences.azure);
    fields = [id, region.toLowerCase(), voice.trim(), keyPresent];
  }
  return createHash("sha256").update(JSON.stringify(fields)).digest("hex");
}

function statusRecord(state: TtsStatusState, fingerprint: string, detail?: string, hint?: string): TtsStatus {
  return { state, summary: ttsStatusDisplay[state].label, fingerprint, detail, hints: hint ? [hint] : undefined };
}

function failureRecord(error: unknown, fingerprint: string): TtsStatus {
  const { state, detail, hint } = classifyTtsFailure(error);
  return statusRecord(state, fingerprint, detail, hint);
}
