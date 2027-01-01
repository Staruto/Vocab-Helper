import assert from "node:assert/strict";
import test from "node:test";
import { VoicevoxJapaneseTtsProvider } from "../../src/tts/providers/voicevox-ja-tts.js";
import { askWithReadings, type VoicevoxQuery } from "../../src/tts/providers/voicevox-readings.js";
import { TtsSessionToken, type SpokenWord } from "../../src/tts/tts.js";

/** What VOICEVOX 0.27.0 answers, with a slash between accent phrases. */
const ENGINE: Record<string, string> = {
  静か: "シズカカ", しずか: "シズカ", シズか: "シズカ",
  角を曲がる: "カクオ/マガル", かどを曲がる: "カドオ/マガル", カドを曲がる: "カドオ/マガル",
  空く: "ムナシク", あく: "アク", アく: "アク",
  他の人: "タノ/ヒト", ほかの人: "ホカノ/ヒト", ホカの人: "ホカノ/ヒト", 他のひと: "タノ/ヒト", 他のヒト: "タノ/ヒト",
  この間はお世話になりました: "コノカンワ/オセワニ/ナリマシタ", このあいだはお世話になりました: "コノ/アイダワ/オセワニ/ナリマシタ",
  このアイダはお世話になりました: "コノ/アイダワ/オセワニ/ナリマシタ", この間はおせわになりました: "コノカンワ/オセワニ/ナリマシタ",
  この間はおセワになりました: "コノカンワ/オセワニ/ナリマシタ",
  "手洗いとうがいをしよう。": "テアライトオガイオ/シヨオ", "手洗いとウガイをしよう。": "テアライト/ウガイオ/シヨオ",
  今何: "イマ/ナニ", 今なん: "イマ/ナン", 今ナン: "コンナン",
  "今暇？": "コンイトマ", "今ひま？": "イマ/ヒマ", "今ヒマ？": "イマ/ヒマ",
  箱根: "ハコネ", 六畳: "ロクジョオ", 回転寿司: "カイテンズシ", "この辺り": "コノ/アタリ", "友だちの家に一泊しました。": "トモダチノ/イエニ/イッパク/シマシタ",
  "この花は何ですか。": "コノ/ハナワ/ナニデスカ", "この花はなんですか。": "コノ/ハナワ/ナンデスカ", "この花はナンですか。": "コノ/ハナワ/ナンデスカ",
  "この辺は静かです。": "コノ/アタリワ/シズカデス", "このへんは静かです。": "コノ/ヘンワ/シズカデス", "このヘンは静かです。": "コノ/ヘンワ/シズカデス",
  日本の米: "ニッポンノ/ベエ", 日本のこめ: "ニッポンノ/コメ", 日本のコメ: "ニッポンノ/コメ", にほんのこめ: "ニホンノ/コメ", ニホンのこめ: "ニホンノ/コメ",
};

function answer(text: string): VoicevoxQuery & { text: string } {
  assert.ok(text in ENGINE, `no answer for ${text}`);
  return { text, accent_phrases: ENGINE[text].split("/").map((phrase) => ({ moras: [...phrase].map((mora) => ({ text: mora })) })) };
}

/** What is said for a text that is asked with one known word, and the texts that the engine was asked for. */
async function say(text: string, word: string, ...readings: string[]): Promise<{ said: string; asked: string[] }> {
  const asked: string[] = [], start = text.indexOf(word);
  const query = await askWithReadings(text, [{ start, end: start + word.length, readings }], async (question) => { asked.push(question); return answer(question); });
  return { said: query.text, asked };
}

function token(): TtsSessionToken {
  return new TtsSessionToken(1, new AbortController().signal, () => true);
}

test("VOICEVOX says a word with the reading that is saved for it", async () => {
  for (const [text, word, readings, said] of [
    ["静か", "静か", ["しずか"], "しずか"],
    ["角を曲がる", "角", ["カド"], "かどを曲がる"],
    ["空く", "空く", ["あく", "すく"], "あく"],
    ["今暇？", "暇", ["ひま"], "今ひま？"],
    // Only the part that is read wrong is written in kana, so that は stays the particle.
    ["この間はお世話になりました", "この間はお世話になりました", ["このあいだはおせわになりました"], "このあいだはお世話になりました"],
    ["他の人", "他の人", ["ほかのひと"], "ほかの人"],
    // A word in hiragana can be read as part of another one.
    ["手洗いとうがいをしよう。", "うがい", ["うがい"], "手洗いとウガイをしよう。"],
  ] as const) assert.equal((await say(text, word, ...readings)).said, said);
});

test("VOICEVOX is asked once for a word that it reads right, also where the word sounds different inside a text", async () => {
  for (const [text, word, reading] of [["箱根", "箱根", "はこね"], ["回転寿司", "寿司", "すし"], ["友だちの家に一泊しました。", "泊", "はく"], ["六畳", "畳", "たたみ"]]) {
    assert.deepEqual(await say(text, word, reading), { said: text, asked: [text] });
  }
  // Readings that are not kana, and engines that do not tell how they read, leave nothing to compare.
  assert.deepEqual((await say("静か", "静か", "静か")).asked, ["静か"]);
  assert.deepEqual(await askWithReadings("静か", [{ start: 0, end: 2, readings: ["しずか"] }], async () => ({ accent_phrases: [] })), { accent_phrases: [] });
});

test("VOICEVOX leaves the rest of the text as it was when it can", async () => {
  const { said, asked } = await say("今何", "何", "なん");
  assert.equal(said, "今なん");
  assert.deepEqual(asked, ["今何", "今なん", "今ナン"]);
});

test("VOICEVOX reads common words in the usual way", async () => {
  assert.equal((await say("この花は何ですか。", "花", "はな")).said, "この花はなんですか。");
  assert.equal((await say("この辺は静かです。", "静か", "しずか")).said, "このへんは静かです。");
  assert.equal((await say("この辺り", "この", "この")).said, "この辺り");
  assert.equal((await say("日本の米", "米", "こめ")).said, "にほんのこめ");
});

test("VOICEVOX makes the sound for the reading that was chosen", async () => {
  const words: SpokenWord[] = [{ start: 0, end: 2, readings: ["しずか"] }];
  const wave = Buffer.from("524946462600000057415645666d74201000000001000100c05d000080bb00000200100064617461020000000000", "hex");
  let synthesized: unknown;
  const provider = new VoicevoxJapaneseTtsProvider({ speaker: 3, fetch: async (url, init) => {
    if (String(url).includes("/audio_query")) return Response.json(answer(new URL(String(url)).searchParams.get("text")!));
    synthesized = JSON.parse(String(init?.body));
    return new Response(wave);
  } });
  await provider.synthesize({ languageCode: "JP", text: "静か", words }, token());
  assert.deepEqual(synthesized, { ...answer("しずか"), speedScale: 1 });
  // A sound that was kept for another reading is not used again.
  const keys = [undefined, words, [{ ...words[0], readings: ["しず"] }]].map((known) => provider.cacheDescriptor({ languageCode: "JP", text: "静か", words: known }).model);
  assert.equal(new Set(keys).size, 3);
});
