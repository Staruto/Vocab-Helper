import type { WorkbookRow } from "../../data/db.js";
import { loadPictures } from "../../data/pictures.js";
import { pictureOf, type Picture } from "../../domain/pictures.js";
import type { Question } from "../../domain/questions.js";
import { pictureSize } from "../display/practice-display.js";
import { PictureOutput } from "./picture-output.js";
import { askPictureSupport } from "./picture-support.js";
import { imageLibrary, type CellSize } from "./sixel.js";

const pictures = loadPictures();
/** The size of a cell, or null while this terminal shows no pictures. */
let cell: CellSize | null = null;
let output: PictureOutput | null = null;
let problem = "This terminal cannot show pictures. Windows Terminal can since version 1.22.";

/** Finds out whether the terminal shows pictures, and returns the output for Ink. */
export async function startPictures(): Promise<NodeJS.WriteStream> {
  cell = pictures.length ? await askPictureSupport(process.stdin, process.stdout) : null;
  if (cell) await imageLibrary().catch(() => {
    cell = null;
    problem = "Pictures need one more package. Close the app and run npm install.";
  });
  output = cell && new PictureOutput(process.stdout);
  return output?.stream ?? process.stdout;
}

export function pictureOutput(): { output: PictureOutput; cell: CellSize } | null {
  return output && cell && { output, cell };
}

/** A word's picture, if the terminal can show it. */
export function pictureFor(workbook: Pick<WorkbookRow, "vocabularyLanguageCode">, { vocabulary }: { vocabulary: string }): Picture | null {
  return output && pictureOf(pictures, workbook.vocabularyLanguageCode, vocabulary);
}

/** Why a test cannot ask with pictures right now, or null when it can. */
export function pictureProblem(): string | null {
  if (!output) return problem;
  return pictureSize(process.stdout.rows, process.stdout.columns) ? null : "The window is too small for pictures.";
}

/** Gives the Meaning questions their pictures, if the page has room for them. */
export function withPictures(workbook: Pick<WorkbookRow, "vocabularyLanguageCode">, questions: Question[]): Question[] {
  if (pictureProblem()) return questions;
  return questions.map((question) => {
    const picture = question.type === "meaning" ? pictureFor(workbook, question.entry) : null;
    return picture ? { ...question, picture } : question;
  });
}
