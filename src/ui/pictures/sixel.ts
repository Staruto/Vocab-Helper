/** Loads the image library when a picture needs it, because it has a part for each system that may be missing. The rest of the app works without it. */
export async function imageLibrary(): Promise<(typeof import("sharp"))["default"]> {
  return (await import("sharp")).default;
}

/** The size of a terminal cell in the pixels of a Sixel image. Windows Terminal always counts 10 x 20 and scales the image to its font. */
export type CellSize = { width: number; height: number };
export const DEFAULT_CELL: CellSize = { width: 10, height: 20 };

/** An image for the terminal, and the cells that it covers. */
export type SixelImage = { data: string; columns: number; rows: number };

/** Windows Terminal keeps 256 colors for an image. */
const MAX_COLORS = 255;
const BAND_HEIGHT = 6;

/** Runs of a character get a count, which is shorter from four on. */
function repeat(character: string, count: number): string {
  return count > 3 ? `!${count}${character}` : character.repeat(count);
}

/** Writes pixels as Sixel data: bands of six rows, and in each band one pass per color. `pixels` has three bytes for each pixel, in at most 256 colors. */
export function encodeSixel(pixels: Uint8Array, width: number, height: number): string {
  const registers = new Map<number, number>();
  const indexes = new Uint16Array(width * height);
  for (let pixel = 0; pixel < indexes.length; pixel++) {
    const color = pixels[pixel * 3] << 16 | pixels[pixel * 3 + 1] << 8 | pixels[pixel * 3 + 2];
    if (!registers.has(color)) registers.set(color, registers.size);
    indexes[pixel] = registers.get(color)!;
  }
  const percent = (value: number): number => Math.round((value & 255) * 100 / 255);
  const palette = [...registers].map(([color, register]) => `#${register};2;${percent(color >> 16)};${percent(color >> 8)};${percent(color)}`).join("");
  const bands: string[] = [];
  for (let top = 0; top < height; top += BAND_HEIGHT) {
    const masks = new Map<number, Uint8Array>();
    for (let row = top; row < Math.min(top + BAND_HEIGHT, height); row++) {
      for (let column = 0; column < width; column++) {
        const register = indexes[row * width + column];
        if (!masks.has(register)) masks.set(register, new Uint8Array(width));
        masks.get(register)![column] |= 1 << (row - top);
      }
    }
    bands.push([...masks].map(([register, mask]) => {
      let line = `#${register}`;
      for (let start = 0, end = 0; start < width; start = end) {
        while (end < width && mask[end] === mask[start]) end++;
        if (end === width && !mask[start]) break; // Nothing of this color is left.
        line += repeat(String.fromCharCode(63 + mask[start]), end - start);
      }
      return line;
    }).join("$"));
  }
  return `\x1bP0;1;0q"1;1;${width};${height}${palette}${bands.join("-")}\x1b\\`;
}

/** Reads a photo or a drawing, and makes it as large as fits in the cells. */
export async function sixelImage(file: string, maxColumns: number, maxRows: number, cell: CellSize = DEFAULT_CELL): Promise<SixelImage> {
  const sharp = await imageLibrary();
  const reduced = await sharp(file, { density: 144 }).resize({ width: maxColumns * cell.width, height: maxRows * cell.height, fit: "inside" }).flatten({ background: "#0c0c0c" })
    .png({ palette: true, colours: MAX_COLORS, dither: 0.6 }).toBuffer();
  const { data, info } = await sharp(reduced).removeAlpha().toColourspace("srgb").raw().toBuffer({ resolveWithObject: true });
  return { data: encodeSixel(data, info.width, info.height), columns: Math.ceil(info.width / cell.width), rows: Math.ceil(info.height / cell.height) };
}
