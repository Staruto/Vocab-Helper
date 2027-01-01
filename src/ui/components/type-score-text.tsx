import { Text } from "ink";
import { TEST_TYPE_NAMES, type TypeScore } from "../../domain/questions.js";
import { RIGHT_COLOR } from "../display/practice-display.js";
import { progressBar } from "../display/workbook-display.js";
import { ProgressText } from "./progress-text.js";

/** Columns for a name, and for a number beside it, in front of a bar. */
export const SCORE_LABEL_WIDTH = 14;
export const SCORE_BAR_WIDTH = 20;

/** How often one type of question was right the first time, such as "Meaning  3 of 4  ━━━━". */
export function TypeScoreText({ score: { type, right, total }, barWidth = SCORE_BAR_WIDTH }: { score: TypeScore; barWidth?: number }): JSX.Element {
  return <>{TEST_TYPE_NAMES[type].padEnd(SCORE_LABEL_WIDTH)}{`${right} of ${total}`.padEnd(SCORE_LABEL_WIDTH)}<ProgressText text={progressBar(right, total, barWidth)} color={RIGHT_COLOR} /></>;
}
