import stringWidth from "string-width";

const graphemeSegmenter = new Intl.Segmenter(undefined, { granularity: "grapheme" });
const graphemeWidths = new Map<string, number>();
const PLAIN_TEXT = /^[ -~]*$/;

/** The characters a reader sees, so an accent or a joined emoji stays in one piece. */
export function splitGraphemes(text: string): string[] {
  return Array.from(graphemeSegmenter.segment(text), ({ segment }) => segment);
}

/** Terminal cells that one character takes. Ink measures with the same library, so its layout and ours agree. */
export function graphemeWidth(grapheme: string): number {
  let width = graphemeWidths.get(grapheme);
  if (width === undefined) {
    // The library leaves out the voicing marks of half-width kana, which take a cell of their own.
    width = stringWidth(grapheme) + (grapheme.slice(1).match(/[\uff9e\uff9f]/g)?.length ?? 0);
    graphemeWidths.set(grapheme, width);
  }
  return width;
}

export function displayWidth(text: string): number {
  if (PLAIN_TEXT.test(text)) return text.length;
  return splitGraphemes(text).reduce((width, grapheme) => width + graphemeWidth(grapheme), 0);
}

function takeToWidth(graphemes: string[], maxWidth: number): string[] {
  let width = 0;
  const end = graphemes.findIndex((grapheme) => (width += graphemeWidth(grapheme)) > maxWidth);
  return end < 0 ? graphemes : graphemes.slice(0, end);
}

export function sliceToWidth(text: string, maxWidth: number): string {
  return takeToWidth(splitGraphemes(text), maxWidth).join("");
}

/** Marks a cut with "…". Cutting in the middle keeps the end, which matters for paths and numbered names. */
export function truncate(text: string, width: number, position: "end" | "middle" = "end"): string {
  if (width <= 0) return "";
  if (displayWidth(text) <= width) return text;
  if (position === "end") return `${sliceToWidth(text, width - 1)}…`;
  const startWidth = Math.floor(width / 2);
  const end = takeToWidth(splitGraphemes(text).reverse(), width - startWidth - 1).reverse().join("");
  return `${sliceToWidth(text, startWidth)}…${end}`;
}

/** Cuts or fills text to exactly `width` cells. */
export function padLine(text: string, width: number, position: "end" | "middle" = "end"): string {
  const clipped = truncate(text, width, position);
  return `${clipped}${" ".repeat(Math.max(0, width - displayWidth(clipped)))}`;
}

export function centerLine(text: string, width: number): string {
  const clipped = truncate(text, width);
  return padLine(`${" ".repeat(Math.max(0, Math.floor((width - displayWidth(clipped)) / 2)))}${clipped}`, width);
}

export function rightLine(text: string, width: number): string {
  const clipped = truncate(text, width);
  return `${" ".repeat(Math.max(0, width - displayWidth(clipped)))}${clipped}`;
}

/** Breaks text into lines wherever the width runs out, as Japanese allows. */
export function wrapText(text: string, width: number): string[] {
  if (width <= 0) return [""];
  const lines: string[] = [];
  let line = "";
  let used = 0;
  for (const grapheme of splitGraphemes(text)) {
    const size = graphemeWidth(grapheme);
    if (line && used + size > width) {
      lines.push(line);
      line = "";
      used = 0;
    }
    line += grapheme;
    used += size;
  }
  return [...lines, line];
}

/** Punctuation that must not begin a line. */
const LINE_END_PUNCTUATION = /^[、。，．！？」』）〉》】：；…,.!?;:)\]]/;

/** Breaks styled text into lines between words, or between any two Japanese or Chinese characters. */
export function wrapSpans<T extends { text: string }>(spans: readonly T[], width: number): T[][] {
  type Piece = { grapheme: string; span: T };
  const units: Piece[][] = [];
  let previous: "space" | "word" | "wide" | "" = "";
  for (const span of spans) {
    for (const grapheme of splitGraphemes(span.text)) {
      const kind = /^\s/.test(grapheme) ? "space" : graphemeWidth(grapheme) > 1 ? "wide" : "word";
      const joined = previous === "" || previous === "space" ? kind === previous : LINE_END_PUNCTUATION.test(grapheme) || (kind === "word" && previous === "word");
      if (joined) units[units.length - 1].push({ grapheme, span });
      else units.push([{ grapheme, span }]);
      previous = kind;
    }
  }
  const lines: Piece[][] = [[]];
  let used = 0;
  function place(pieces: Piece[]): void {
    const size = pieces.reduce((sum, { grapheme }) => sum + graphemeWidth(grapheme), 0);
    if (used && used + size > width) {
      lines.push([]);
      used = 0;
      if (/^\s/.test(pieces[0].grapheme)) return;
    }
    if (size > width && pieces.length > 1) { for (const piece of pieces) place([piece]); return; }
    lines[lines.length - 1].push(...pieces);
    used += size;
  }
  units.forEach(place);
  return lines.map((pieces) => {
    const line: Array<{ source: T; text: string }> = [];
    for (const { grapheme, span } of pieces) {
      if (line.at(-1)?.source === span) line[line.length - 1].text += grapheme;
      else line.push({ source: span, text: grapheme });
    }
    return line.map(({ source, text }) => ({ ...source, text }));
  });
}
