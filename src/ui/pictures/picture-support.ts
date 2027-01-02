import { setTimeout as delay } from "node:timers/promises";
import { DEFAULT_CELL, type CellSize } from "./sixel.js";

const SIXEL_FEATURE = "4";
/** A terminal answers within a few milliseconds. One that never does must not hold up the app. */
const ANSWER_TIMEOUT = 300;

/** What a terminal answered to `ASK`: the size of its cells when it can show pictures, null when it cannot, or undefined while the answer is not complete. */
export function readPictureSupport(answer: string): CellSize | null | undefined {
  const features = /\x1b\[\?([\d;]*)c/.exec(answer)?.[1];
  if (features === undefined) return undefined;
  if (!features.split(";").includes(SIXEL_FEATURE)) return null;
  const size = /\x1b\[6;(\d+);(\d+)t/.exec(answer);
  return size && Number(size[1]) && Number(size[2]) ? { width: Number(size[2]), height: Number(size[1]) } : DEFAULT_CELL;
}

/** Asks for the size of a cell, and then for the terminal's features, which every terminal answers. */
const ASK = "\x1b[16t\x1b[c";

/** Asks the terminal whether it can show Sixel pictures. Call it before Ink starts, because the answer arrives like typed keys. `VOCAB_HELPER_PICTURES` can say `on` or `off` instead. */
export async function askPictureSupport(stdin: NodeJS.ReadStream, stdout: NodeJS.WriteStream): Promise<CellSize | null> {
  const setting = process.env.VOCAB_HELPER_PICTURES?.toLowerCase();
  if (setting === "off") return null;
  if (setting === "on") return DEFAULT_CELL;
  let answer = "";
  const answered = new Promise<void>((resolve) => {
    const read = (): void => {
      for (let chunk: unknown; (chunk = stdin.read()) !== null;) answer += String(chunk);
      if (readPictureSupport(answer) !== undefined) resolve();
    };
    stdin.on("readable", read);
    void delay(ANSWER_TIMEOUT).then(resolve);
  });
  stdin.setRawMode(true);
  stdout.write(ASK);
  await answered;
  stdin.removeAllListeners("readable");
  stdin.setRawMode(false);
  return readPictureSupport(answer) ?? null;
}
