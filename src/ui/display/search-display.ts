import type { EntryRow, WorkbookRow } from "../../data/db.js";

const MAX_NAMES = 2;

/** What the other workbooks have for a search, such as `3 more matches in Japanese N5`. Empty when there is nothing to say. */
export function otherMatchesNote({ query, own, others, otherWorkbooks, searchOthers }: {
  query: string; own: EntryRow[]; others: EntryRow[]; otherWorkbooks: WorkbookRow[]; searchOthers: boolean;
}): string {
  if (!otherWorkbooks.length) return "";
  const places = (workbooks: WorkbookRow[]) => workbooks.length > MAX_NAMES ? `${workbooks.length} other workbooks` : workbooks.map(({ name }) => name).join(" and ");
  if (!query) return searchOthers ? `Also searches ${places(otherWorkbooks)}` : "";
  const found = places(otherWorkbooks.filter(({ id }) => others.some((entry) => entry.workbookId === id)));
  if (searchOthers) return `${own.length || "None"} in this workbook, ${others.length ? `${others.length} in ${found}` : `none in ${places(otherWorkbooks)}`}`;
  if (others.length) return `${others.length}${own.length ? " more" : ""} ${others.length === 1 ? "match" : "matches"} in ${found}`;
  return own.length ? "" : `No match in ${places(otherWorkbooks)} either`;
}
