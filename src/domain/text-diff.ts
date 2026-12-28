/** Part of a value, marked when the other version does not have it. */
export type DiffSpan = { text: string; changed: boolean };

// Splits Japanese and Chinese into words too, although they have no spaces between them.
const segmenter = new Intl.Segmenter("ja", { granularity: "word" });
const words = (text: string) => Array.from(segmenter.segment(text), (part) => part.segment);
const letterCount = (parts: string[]) => parts.join("").replace(/[\s\p{P}]/gu, "").length;

/** Beyond this many word pairs, comparing is slow and the highlights would not help. */
const MAX_COMPARISONS = 250_000;
/** Share of the text both versions must have in common. Below it, nearly everything would be marked. */
const MIN_SIMILARITY = 0.5;

/** Marks the words that differ between two versions of a value. A value that was rewritten is left unmarked. */
export function diffWords(before: string, after: string): { before: DiffSpan[]; after: DiffSpan[] } {
  const unmarked = { before: [{ text: before, changed: false }], after: [{ text: after, changed: false }] };
  const left = words(before); const right = words(after);
  if (!before || !after || left.length * right.length > MAX_COMPARISONS) return unmarked;

  // common[i][j] is the length of the longest shared word sequence of left[i..] and right[j..].
  const common = Array.from({ length: left.length + 1 }, () => new Uint32Array(right.length + 1));
  for (let i = left.length - 1; i >= 0; i--) {
    for (let j = right.length - 1; j >= 0; j--) {
      common[i][j] = left[i] === right[j] ? common[i + 1][j + 1] + 1 : Math.max(common[i + 1][j], common[i][j + 1]);
    }
  }
  const leftKept = left.map(() => false); const rightKept = right.map(() => false);
  for (let i = 0, j = 0; i < left.length && j < right.length;) {
    if (left[i] === right[j]) { leftKept[i++] = true; rightKept[j++] = true; }
    else if (common[i + 1][j] >= common[i][j + 1]) i++;
    else j++;
  }
  const shared = letterCount(left.filter((_, index) => leftKept[index]));
  // Text added around a short value is still worth marking.
  const extended = after.includes(before) || before.includes(after);
  if (!shared || !extended && 2 * shared < MIN_SIMILARITY * (letterCount(left) + letterCount(right))) return unmarked;
  return { before: toSpans(left, leftKept), after: toSpans(right, rightKept) };
}

function toSpans(parts: string[], kept: boolean[]): DiffSpan[] {
  const spans: DiffSpan[] = [];
  parts.forEach((text, index) => {
    // A space between two changed words belongs to the change.
    const changed = !kept[index] || (!text.trim() && index > 0 && index < parts.length - 1 && !kept[index - 1] && !kept[index + 1]);
    const last = spans.at(-1);
    if (last && last.changed === changed) last.text += text;
    else spans.push({ text, changed });
  });
  return spans;
}
