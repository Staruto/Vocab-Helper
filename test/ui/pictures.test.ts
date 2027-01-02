import assert from "node:assert/strict";
import { EventEmitter } from "node:events";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test, { after } from "node:test";
import sharp from "sharp";
import { loadPictures } from "../../src/data/pictures.js";
import { pictureOf } from "../../src/domain/pictures.js";
import { pictureSize } from "../../src/ui/display/practice-display.js";
import { PictureOutput } from "../../src/ui/pictures/picture-output.js";
import { readPictureSupport } from "../../src/ui/pictures/picture-support.js";
import { encodeSixel, sixelImage } from "../../src/ui/pictures/sixel.js";

// The real pictures are not in the repository, so the tests make their own.
const folder = mkdtempSync(join(tmpdir(), "vocabhelper-pictures-"));
after(() => rmSync(folder, { recursive: true, force: true }));
writeFileSync(join(folder, "oki.svg"), '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 4 3"><rect width="4" height="3" fill="blue"/></svg>');
await sharp({ create: { width: 80, height: 60, channels: 3, background: "red" } }).jpeg().toFile(join(folder, "tako.jpg"));
writeFileSync(join(folder, "pictures.json"), JSON.stringify([["凧", "tako.jpg"], ["沖", "oki.svg"], ["屋根", "missing.jpg"]].map(([word, file]) => ({ language: "JP", word, file }))));

test("a word gets its picture from the folder, if the file is there", () => {
  const pictures = loadPictures(folder);
  assert.equal(pictureOf(pictures, "JP", "凧")?.file, join(folder, "tako.jpg"));
  assert.equal(pictureOf(pictures, "EN", "凧"), null);
  assert.equal(pictureOf(pictures, "JP", "屋根"), null);
  assert.deepEqual(loadPictures(join(folder, "nowhere")), []);
});

test("sixel data has a register for each color, and a pass for each color of a band", () => {
  const red = [255, 0, 0], blue = [0, 0, 255];
  const pixels = Uint8Array.from([...Array(5).fill(red), blue, ...Array(6).fill(blue)].flat());
  assert.equal(encodeSixel(pixels, 6, 2), '\x1bP0;1;0q"1;1;6;2#0;2;100;0;0#1;2;0;0;100#0!5@$#1!5AB\x1b\\');
});

test("a photo and a drawing fit in their cells", async () => {
  for (const word of ["凧", "沖"]) {
    const { columns, rows, data } = await sixelImage(pictureOf(loadPictures(folder), "JP", word)!.file, 27, 10);
    assert.deepEqual([columns, rows], [27, 10]);
    assert.ok(data.startsWith("\x1bP") && data.endsWith("\x1b\\"));
  }
});

test("only a terminal that names Sixel among its features shows pictures", () => {
  assert.equal(readPictureSupport("\x1b[6;20"), undefined);
  assert.equal(readPictureSupport("\x1b[?61;6;7;22c"), null);
  assert.equal(readPictureSupport("\x1b[?64c"), null);
  assert.deepEqual(readPictureSupport("\x1b[?61;4;6;22c"), { width: 10, height: 20 });
  assert.deepEqual(readPictureSupport("\x1b[6;28;14t\x1b[?61;4;6;22c"), { width: 14, height: 28 });
});

test("a picture needs a tall window, and gets no more than 20 rows", () => {
  assert.equal(pictureSize(34, 124), null);
  assert.deepEqual(pictureSize(35, 124), { columns: 22, rows: 8 });
  assert.deepEqual(pictureSize(52, 124), { columns: 54, rows: 20 });
  assert.equal(pictureSize(52, 20), null);
});

test("while a picture is shown, only changed lines are written, and other frames draw it again", () => {
  const written: string[] = [];
  const target = Object.assign(new EventEmitter(), { columns: 80, write: (text: string) => { written.push(text); return true; } });
  const output = new PictureOutput(target as unknown as NodeJS.WriteStream);
  const frame = (...lines: string[]): string => { written.length = 0; output.stream.write(`\x1b[2K\x1b[1A\x1b[2K\x1b[G${lines.join("\n")}\n`); return written.join(""); };
  assert.equal(output.stream.columns, 80);
  assert.ok(frame("title", "", "", "> ").startsWith("\x1b[2K")); // Without a picture, a frame passes as it is.
  written.length = 0;
  output.show({ data: "<picture>", columns: 4, rows: 2 }, { top: 1, left: 3 });
  assert.equal(written.join(""), "\x1b[?2026h\x1b7\x1b[2;4H<picture>\x1b8\x1b[?2026l");
  assert.equal(frame("title", "", "", "> a"), "\x1b[?2026h\x1b[4;1H\x1b[2K> a\x1b[5;1H\x1b[?2026l");
  assert.match(frame("title", "", "", "> a", "more"), /more\n\x1b7\x1b\[2;4H<picture>/);
  assert.match(frame("title", "text", "", "> a", "more"), /<picture>/);
  written.length = 0;
  target.emit("resize");
  assert.match(written.join(""), /<picture>/);
  written.length = 0;
  output.hide();
  assert.equal(written.join(""), "\x1b7\x1b[2;4H    \x1b[3;4H    \x1b8");
  assert.doesNotMatch(frame("title", "", "", "> ab", "more"), /<picture>/);
});
