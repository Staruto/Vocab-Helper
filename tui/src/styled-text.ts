export type StyledTextSpan = { text: string; highlight: boolean; translation?: boolean };

export function parseExampleSentence(value: string): StyledTextSpan[] | null {
  const pairs = new Map<number, { end: number; nested: boolean; kind: "highlight" | "translation" }>();
  const stack: Array<{ start: number; opener: "{" | "("; nested: boolean }> = [];
  for (let index = 0; index < value.length; index++) {
    const character = value[index];
    if (character === "{" || character === "(") {
      const parent = stack.at(-1);
      if (parent) parent.nested = true;
      stack.push({ start: index, opener: character, nested: false });
    } else if (character === "}" || character === ")") {
      const opening = stack.at(-1);
      if (opening && ((opening.opener === "{" && character === "}") || (opening.opener === "(" && character === ")"))) {
        stack.pop();
        pairs.set(opening.start, { end: index, nested: opening.nested, kind: opening.opener === "{" ? "highlight" : "translation" });
      }
    }
  }
  const spans: StyledTextSpan[] = [];
  let found = false;
  let plainStart = 0;
  for (let index = 0; index < value.length; index++) {
    const pair = pairs.get(index);
    if (!pair) continue;
    if (!pair.nested) {
      if (index > plainStart) spans.push({ text: value.slice(plainStart, index), highlight: false });
      if (pair.end > index + 1) {
        spans.push(pair.kind === "highlight"
          ? { text: value.slice(index + 1, pair.end), highlight: true }
          : { text: value.slice(index + 1, pair.end), highlight: false, translation: true });
      }
      plainStart = pair.end + 1;
      found = true;
    }
    // Completed nested groups stay literal, including their inner pairs.
    index = pair.end;
  }
  if (!found) return null;
  if (plainStart < value.length) spans.push({ text: value.slice(plainStart), highlight: false });
  return spans;
}

export function wrapStyledText(spans: StyledTextSpan[], width: number, measure: (text: string) => number): StyledTextSpan[][] {
  const lines: StyledTextSpan[][] = [];
  let line: StyledTextSpan[] = [];
  let text = "";
  for (const span of spans) {
    for (const char of Array.from(span.text)) {
      if (text && measure(text + char) > Math.max(1, width)) {
        lines.push(line);
        line = [];
        text = "";
      }
      const last = line.at(-1);
      if (last?.highlight === span.highlight && Boolean(last.translation) === Boolean(span.translation)) last.text += char;
      else line.push({ text: char, highlight: span.highlight, ...(span.translation ? { translation: true } : {}) });
      text += char;
    }
  }
  lines.push(line);
  return lines;
}
