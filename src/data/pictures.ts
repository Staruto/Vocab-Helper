import { existsSync, readFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import type { Picture } from "../domain/pictures.js";

/** The folder with the pictures and their list, beside `src` and `dist` like the database. Git ignores it, so it may be missing. */
function pictureFolder(): string {
  return process.env.VOCAB_HELPER_PICTURES_PATH?.trim() || resolve(dirname(fileURLToPath(import.meta.url)), "..", "..", "pictures");
}

/** The pictures that are there, with full paths. Nothing of this is in the database. */
export function loadPictures(folder = pictureFolder()): Picture[] {
  try {
    const pictures = JSON.parse(readFileSync(join(folder, "pictures.json"), "utf8")) as Picture[];
    return pictures.map((picture) => ({ ...picture, file: resolve(folder, picture.file) })).filter(({ file }) => existsSync(file));
  } catch {
    return []; // Words are asked without pictures then.
  }
}
