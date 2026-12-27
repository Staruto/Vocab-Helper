import { VOCABULARY_PAGE_SIZE } from "../../state/list-navigation.js";
import { COMMAND_SUGGESTION_ROWS } from "../commands.js";

export type VocabularyPanel = "status" | "palette" | "listOrder";

type VocabularyScreenLayout = {
  /** Entries per page. Depends only on terminal height, so opening a panel never repaginates. */
  pageSize: number;
  /** Entries drawn right now; a panel below the command input may temporarily cover the rest of the page. */
  tableRows: number;
  showProgress: boolean;
  statusRows: number;
  suggestionRows: number;
  spaciousPanel: boolean;
};

const FIXED_ROWS = 11; // Title, table header and borders, search bar, and command input.
const PROGRESS_ROWS = 3; // Daily progress and the blank row above the command input.
const MIN_ROWS_WITH_PROGRESS = 24;
const MAX_STATUS_ROWS = 5;
const LIST_ORDER_ROWS = 6;
const LIST_ORDER_SPACER_ROWS = 3;

const clamp = (value: number, min: number, max: number): number => Math.max(min, Math.min(value, max));

export function vocabularyScreenLayout(terminalRows: number, panel: VocabularyPanel = "status"): VocabularyScreenLayout {
  const showProgress = terminalRows >= MIN_ROWS_WITH_PROGRESS;
  // Ink clears and repaints the whole terminal once output reaches its full height, so leave one row free.
  const room = terminalRows - 1 - FIXED_ROWS - (showProgress ? PROGRESS_ROWS : 0);
  const statusRows = clamp(room - VOCABULARY_PAGE_SIZE, 1, MAX_STATUS_ROWS);
  const pageSize = clamp(room - statusRows, 1, VOCABULARY_PAGE_SIZE);
  const suggestionRows = clamp(room - 1, 1, COMMAND_SUGGESTION_ROWS);
  const compactPanelRows = panel === "palette" ? suggestionRows : LIST_ORDER_ROWS;
  const spacerRows = panel === "palette" ? 1 : LIST_ORDER_SPACER_ROWS;
  const spaciousPanel = room > compactPanelRows + spacerRows;
  const panelRows = panel === "status" ? statusRows : compactPanelRows + (spaciousPanel ? spacerRows : 0);
  return {
    pageSize,
    tableRows: panel === "status" ? pageSize : clamp(room - panelRows, 0, pageSize),
    showProgress, statusRows, suggestionRows, spaciousPanel,
  };
}
