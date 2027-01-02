import { execFile } from "node:child_process";
import { tmpdir } from "node:os";
import { basename, extname, join } from "node:path";
import { imageLibrary } from "./sixel.js";

const OPENERS: Partial<Record<NodeJS.Platform, string>> = { win32: "explorer.exe", darwin: "open" };

/** A file that a photo viewer can open. It may not know SVG, so drawings are saved as a PNG first. */
async function viewerFile(file: string): Promise<string> {
  if (extname(file).toLowerCase() !== ".svg") return file;
  const path = join(tmpdir(), `vocabhelper-${basename(file, extname(file))}.png`);
  const sharp = await imageLibrary();
  await sharp(file, { density: 144 }).png().toFile(path);
  return path;
}

/** Opens a picture in the app that the system uses for pictures. */
export async function openPicture(file: string): Promise<void> {
  const path = await viewerFile(file).catch(() => file);
  // Explorer reports an error even when it opened the file, so its result says nothing.
  execFile(OPENERS[process.platform] ?? "xdg-open", [path], () => {});
}
