import type { SixelImage } from "./sixel.js";

/** Where a picture is, in cells from the top left corner of the terminal. */
export type PicturePlace = { top: number; left: number };
type ShownPicture = PicturePlace & { image: SixelImage };

/** What Ink writes before a frame: it erases the lines of the last one, from the bottom to the top. */
const ERASE_LAST_FRAME = /^(?:\x1b\[2K(?:\x1b\[1A)?)+\x1b\[G/;
const BEGIN_UPDATE = "\x1b[?2026h"; // The terminal shows everything up to the end at once. Terminals that do not know this ignore it.
const END_UPDATE = "\x1b[?2026l";

const moveTo = (row: number, column: number): string => `\x1b[${row + 1};${column + 1}H`;

/**
 * The terminal as Ink writes to it, with a picture on top. Ink writes whole frames and knows nothing about pictures, so each frame would erase the picture.
 * While there is one, only the lines that changed are written, so typing an answer leaves the picture alone. Other frames draw it again.
 * Without a picture, everything passes unchanged.
 */
export class PictureOutput {
  /** Pass this to Ink as its output. */
  readonly stream: NodeJS.WriteStream;
  private shown: ShownPicture | null = null;
  private lines: string[] = [];

  constructor(private readonly target: NodeJS.WriteStream) {
    const write = (chunk: unknown, ...rest: unknown[]): boolean => this.write(chunk, rest);
    this.stream = new Proxy(target, {
      get: (stream, name) => {
        if (name === "write") return write;
        const value: unknown = Reflect.get(stream, name, stream);
        return typeof value === "function" ? value.bind(stream) : value;
      },
    });
    target.on("resize", () => { if (this.shown) target.write(BEGIN_UPDATE + this.drawing(this.shown) + END_UPDATE); });
  }

  /** Draws a picture on rows that the page leaves blank, until `hide`. */
  show(image: SixelImage, place: PicturePlace): void {
    this.hide();
    this.shown = { ...place, image };
    this.target.write(BEGIN_UPDATE + this.drawing(this.shown) + END_UPDATE);
  }

  hide(): void {
    if (!this.shown) return;
    const { top, left, image } = this.shown;
    this.shown = null;
    const blank = " ".repeat(image.columns);
    this.target.write(`\x1b7${Array.from({ length: image.rows }, (_, row) => moveTo(top + row, left) + blank).join("")}\x1b8`);
  }

  private drawing({ top, left, image }: ShownPicture): string {
    return `\x1b7${moveTo(top, left)}${image.data}\x1b8`;
  }

  private write(chunk: unknown, rest: unknown[]): boolean {
    const pass = (data: unknown): boolean => (this.target.write as (data: unknown, ...rest: unknown[]) => boolean).call(this.target, data, ...rest);
    if (typeof chunk !== "string") return pass(chunk);
    if (!ERASE_LAST_FRAME.test(chunk)) {
      if (chunk.includes("\n")) this.lines = []; // Something else than a usual frame, so the next one is written in full.
      return pass(chunk);
    }
    const last = this.lines;
    this.lines = chunk.replace(ERASE_LAST_FRAME, "").split("\n");
    const { shown, lines } = this;
    if (!shown) return pass(chunk);
    const changed = lines.flatMap((line, row) => line === last[row] ? [] : [row]);
    const coversPicture = changed.some((row) => row >= shown.top && row < shown.top + shown.image.rows);
    const update = lines.length !== last.length || coversPicture ? chunk + this.drawing(shown)
      : changed.map((row) => `${moveTo(row, 0)}\x1b[2K${lines[row]}`).join("") + moveTo(lines.length - 1, 0);
    return pass(BEGIN_UPDATE + update + END_UPDATE);
  }
}
