import { VOCABULARY_PAGE_SIZE } from "../../state/list-navigation.js";
import { COMMAND_SUGGESTION_ROWS } from "../commands.js";

export type VocabularyPanel = "status" | "palette" | "listOrder";

type VocabularyScreenLayout = {
  /** Entries per page. Depends only on terminal height, so opening a panel never repaginates. */
  pageSize: number;
  /** Entries drawn right now; a panel below the command input or a long message may temporarily cover the rest of the page. */
  tableRows: number;
  suggestionRows: number;
  /** A short terminal shows a message in place of the key hints. */
  messageReplacesHints: boolean;
};

export const LIST_ORDER_ROWS = 5; // A heading and four choices.
const FIXED_ROWS = 12; // Title, table header and borders, search box, command input, and key hints.
const MIN_ROWS_WITH_MESSAGE_ROW = 20;

const clamp = (value: number, min: number, max: number): number => Math.max(min, Math.min(value, max));

export function vocabularyScreenLayout(terminalRows: number, panel: VocabularyPanel = "status", messageRows = 1): VocabularyScreenLayout {
  const messageReplacesHints = terminalRows < MIN_ROWS_WITH_MESSAGE_ROW;
  // Ink clears and repaints the whole terminal once output reaches its full height, so leave one row free.
  const room = terminalRows - 1 - FIXED_ROWS - (messageReplacesHints ? 0 : 1);
  const pageSize = clamp(room, 1, VOCABULARY_PAGE_SIZE);
  const suggestionRows = clamp(room, 1, COMMAND_SUGGESTION_ROWS);
  const covered = (panel === "palette" ? suggestionRows : panel === "listOrder" ? LIST_ORDER_ROWS : 0) + Math.max(0, messageRows - 1);
  return { pageSize, tableRows: covered ? clamp(room - covered, 0, pageSize) : pageSize, suggestionRows, messageReplacesHints };
}
