import assert from "node:assert/strict";
import test from "node:test";
import { editTextArea, insertRecord, layoutTextArea, nextBlankField, textAreaActions, textAreaCursorRow, type TextAreaMove, type TextAreaState } from "../../src/ui/text-area-model.js";

/** Feeds chunks to the editor the way the terminal would. */
function type(chunks: string[], start: TextAreaState = { text: "", cursor: 0 }, width = 80): TextAreaState {
  let state = start; let afterReturn = false; let column: number | undefined;
  for (const chunk of chunks) {
    for (const action of textAreaActions(chunk, afterReturn)) { const next = editTextArea(state, action, width, 5, column); column = next.column; state = { text: next.text, cursor: next.cursor }; }
    afterReturn = chunk.endsWith("\r");
  }
  return state;
}

test("a paste gives the same text however the terminal delivers it", () => {
  const expected = "Japanese: 連休\nEnglish: holidays\n\nJapanese: 休暇";
  for (const lineBreak of ["\r", "\n", "\r\n"]) {
    const paste = expected.replaceAll("\n", lineBreak);
    assert.equal(type([paste]).text, expected);
    assert.equal(type([`\x1b[200~${paste}\x1b[201~`]).text, expected);
    assert.equal(type(Array.from(paste)).text, expected);
    for (let split = 1; split < paste.length; split++) assert.equal(type([paste.slice(0, split), paste.slice(split)]).text, expected);
  }
  assert.equal(type(["\uFEFFa\tb\x00\x1b[31mc\x1b[0m"]).text, "a bc");
});

test("keys edit whole characters across lines", () => {
  const start = { text: "が\n👨‍👩‍👧x", cursor: 0 };
  assert.deepEqual(type(["\x1b[C", "\x1b[C", "\x1b[C"], start).cursor, start.text.length - 1);
  assert.equal(type(["\x1b[F", "\x1b[3~"], start).text, "が👨‍👩‍👧x");
  assert.equal(type(["\x7f", "\x7f", "\x7f"], { ...start, cursor: start.text.length }).text, "が");
  assert.equal(type(["\x1b[H", "\x1b[D"], start).cursor, 0);
  assert.deepEqual(type(["\x7f"], start), start);
  assert.equal(type(["\x1b[H"], { text: "\nab", cursor: 3 }).cursor, 1);
  assert.equal(type(["\x1b[H"], { text: "\nab", cursor: 0 }).cursor, 0);
});

test("long lines wrap, and Up and Down follow what is on screen", () => {
  const text = "aaaa bbbb cccc\n漢字漢字漢字";
  const rows = layoutTextArea(text, 10);
  assert.deepEqual(rows.map((row) => [text.slice(row.start, row.end), row.line, row.first]), [["aaaa bbbb ", 0, true], ["cccc", 0, false], ["漢字漢字漢", 1, true], ["字", 1, false]]);
  assert.equal(rows.map((row) => text.slice(row.start, row.end)).join("").length, text.length - 1);
  const down = (cursor: number, ...moves: TextAreaMove[]) => {
    let state: TextAreaState & { column?: number } = { text, cursor };
    for (const move of moves) state = editTextArea(state, { kind: "move", move }, 10, 5, state.column);
    return state.cursor;
  };
  assert.equal(down(7, "down"), 14); // Clamped to the short row...
  assert.equal(down(7, "down", "down"), 18); // ...and back to the original column.
  assert.equal(down(9, "down", "up"), 9);
  assert.equal(down(0, "pageDown"), rows[3].start);
  assert.equal(textAreaCursorRow(rows, 10), 1);
});

test("a blank record goes after the current one, and Enter walks through its fields", () => {
  const block = "Word: \nMeaning: \nTags: ";
  assert.deepEqual(insertRecord({ text: "", cursor: 0 }, block), { text: block, cursor: 6 });
  assert.deepEqual(insertRecord({ text: "Word: a\nMeaning: b\n\nWord: c", cursor: 3 }, block), { text: `Word: a\nMeaning: b\n\n${block}\n\nWord: c`, cursor: 26 });
  assert.deepEqual(insertRecord({ text: "Word: a\n", cursor: 8 }, block), { text: `Word: a\n\n${block}`, cursor: 15 });
  assert.equal(nextBlankField({ text: block, cursor: 6 }), 16);
  assert.equal(nextBlankField({ text: block, cursor: 3 }), null);
  assert.equal(nextBlankField({ text: "Word: a\nMeaning: b", cursor: 7 }), null);
});
