import { isTtsWave } from "./tts-audio.js";

type TtsFailureKind = "config" | "connection" | "timeout" | "http" | "voice" | "response" | "engine";
export type TtsFailureState = "not-configured" | "unreachable" | "rejected" | "error";

export class TtsFailure extends Error {
  constructor(
    readonly kind: TtsFailureKind,
    message: string,
    readonly status?: number,
    readonly refusedVoiceOrRegion = false,
    readonly hint?: string,
  ) { super(message); }
}

export function classifyTtsFailure(error: unknown): { state: TtsFailureState; detail: string; hint?: string } {
  if (!(error instanceof TtsFailure)) return { state: "error", detail: "The engine operation failed." };
  const { kind, message, status, refusedVoiceOrRegion, hint } = error;
  if (kind === "config") return { state: "not-configured", detail: message, hint };
  if (kind === "connection" || kind === "timeout") return { state: "unreachable", detail: message };
  if (kind === "voice" || status === 401 || status === 403 || refusedVoiceOrRegion) return { state: "rejected", detail: message };
  return { state: "error", detail: message };
}

const networkCodes = new Set(["ECONNREFUSED", "ENOTFOUND", "EAI_AGAIN", "ETIMEDOUT", "UND_ERR_CONNECT_TIMEOUT", "UND_ERR_HEADERS_TIMEOUT", "UND_ERR_BODY_TIMEOUT"]);

function connectionFailure(error: unknown): string | undefined {
  if (!(error instanceof Error)) return;
  if ("code" in error && typeof error.code === "string" && networkCodes.has(error.code)) {
    if (error.code === "ECONNREFUSED") return "Connection refused";
    if (error.code === "ENOTFOUND" || error.code === "EAI_AGAIN") return "DNS lookup failed";
    return "Connection timed out";
  }
  if (error instanceof AggregateError) {
    for (const cause of error.errors) {
      const detail = connectionFailure(cause);
      if (detail) return detail;
    }
  }
  return connectionFailure(error.cause);
}

async function namesVoiceOrRegion(response: Response): Promise<boolean> {
  const reader = response.body?.getReader();
  if (!reader) return false;
  const decoder = new TextDecoder();
  let body = "";
  let remaining = 4_096;
  try {
    while (remaining > 0) {
      const { done, value } = await reader.read();
      if (done) break;
      body += decoder.decode(value.subarray(0, remaining), { stream: true });
      remaining -= value.length;
    }
    body += decoder.decode();
    return /\b(?:voice|region|speaker|style)\b|(?:voice|region|speaker|style)(?:NotFound|Invalid|Unsupported)|(?:音声|話者|スタイル).*(?:存在し|見つかり)/iu.test(body);
  } finally {
    void reader.cancel().catch(() => undefined);
    reader.releaseLock();
  }
}

export async function ttsRequest<Body>(
  fetcher: typeof fetch, url: string, init: RequestInit, signal: AbortSignal, timeoutMs: number,
  stage: string, readBody: (response: Response) => Promise<Body>,
  { followRedirects = false, classifyRefusal = false }: { followRedirects?: boolean; classifyRefusal?: boolean } = {},
): Promise<Body> {
  const timeout = AbortSignal.timeout(timeoutMs);
  const requestSignal = AbortSignal.any([signal, timeout]);
  try {
    requestSignal.throwIfAborted();
    const response = await fetcher(url, { ...init, signal: requestSignal, redirect: followRedirects ? "follow" : "manual" });
    requestSignal.throwIfAborted();
    if (!response.ok) {
      const status = response.status;
      const inspectBody = classifyRefusal && (status === 400 || status === 404);
      if (!inspectBody) void response.body?.cancel().catch(() => undefined);
      if (status >= 300 && status < 400) throw new TtsFailure("http", `${stage} returned a redirect.`, status);
      const refused = inspectBody && await namesVoiceOrRegion(response);
      throw new TtsFailure("http", `${stage} returned HTTP ${status}.`, status, refused);
    }
    const body = await readBody(response);
    requestSignal.throwIfAborted();
    return body;
  } catch (error) {
    if (signal.aborted) throw signal.reason;
    if (timeout.aborted) throw new TtsFailure("timeout", `${stage} timed out.`);
    if (error instanceof TtsFailure) throw error;
    const connection = connectionFailure(error);
    if (connection) throw new TtsFailure("connection", connection);
    throw new TtsFailure("response", `${stage} failed.`);
  }
}

export async function ttsJson(response: Response, message: string): Promise<unknown> {
  try { return await response.json() as unknown; }
  catch (error) {
    if (error instanceof SyntaxError) throw new TtsFailure("response", message);
    throw error;
  }
}

export async function ttsWave(response: Response, message: string): Promise<Uint8Array<ArrayBuffer>> {
  const data = new Uint8Array(await response.arrayBuffer());
  if (!isTtsWave(data)) throw new TtsFailure("response", message);
  return data;
}
