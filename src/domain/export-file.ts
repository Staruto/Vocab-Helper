import { existsSync } from "node:fs";
import { writeFile } from "node:fs/promises";
import { homedir } from "node:os";
import { extname, join, resolve } from "node:path";
import { localCalendarDay } from "./calendar.js";
import { cleanImportPath } from "./import.js";

const isCode = (error: unknown, code: string): boolean => error instanceof Error && "code" in error && error.code === code;

/** A workbook's name without the characters that Windows does not allow in file names. */
function fileName(name: string): string {
  return name.replace(/[<>:"/\\|?*\x00-\x1f]/g, " ").replace(/\s+/g, " ").trim().slice(0, 100) || "Workbook";
}

function downloadsFolder(): string {
  const downloads = join(homedir(), "Downloads");
  return existsSync(downloads) ? downloads : homedir();
}

/**
 * Saves exported words as a new .txt file and returns its path. Without a path, the file goes to the downloads folder and is named
 * after the workbook and the day. A file that is already there is never replaced.
 */
export async function saveExportFile(text: string, workbookName: string, path?: string): Promise<string> {
  const save = (file: string) => writeFile(file, text, { encoding: "utf8", flag: "wx" });
  if (path) {
    const named = resolve(cleanImportPath(path));
    const file = extname(named) ? named : `${named}.txt`;
    if (extname(file).toLowerCase() !== ".txt") throw new Error("/import reads .txt files only, so the name must end in .txt.");
    try { await save(file); } catch (error) {
      if (isCode(error, "EEXIST")) throw new Error(`${file} already exists. Choose another name.`);
      if (isCode(error, "ENOENT")) throw new Error(`The folder of ${file} does not exist.`);
      throw error;
    }
    return file;
  }
  const base = join(downloadsFolder(), `${fileName(workbookName)} ${localCalendarDay()}`);
  for (let number = 1; ; number++) {
    const file = `${base}${number > 1 ? ` (${number})` : ""}.txt`;
    try { await save(file); return file; } catch (error) { if (!isCode(error, "EEXIST")) throw error; }
  }
}
