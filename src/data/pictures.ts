import { existsSync, readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import type { Picture } from "../domain/pictures.js";

/** The folder with the pictures and their list. It is beside `src` and `dist`, so both find it. */
const PICTURE_FOLDER = new URL("../../pictures/", import.meta.url);

/** The pictures that are there, with full paths. Nothing of this is in the database. */
export function loadPictures(folder: URL = PICTURE_FOLDER): Picture[] {
  try {
    const pictures = JSON.parse(readFileSync(new URL("pictures.json", folder), "utf8")) as Picture[];
    return pictures.map((picture) => ({ ...picture, file: fileURLToPath(new URL(picture.file, folder)) })).filter(({ file }) => existsSync(file));
  } catch {
    return []; // Words are asked without pictures then.
  }
}
