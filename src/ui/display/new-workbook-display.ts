import { isActiveAttribute } from "../../domain/attributes.js";
import type { WorkbookSetup } from "../../domain/workbook-setup.js";
import { usableRows } from "../viewport.js";

const WIDE_TERMINAL = 110;
const MIN_FULL_HEIGHT = 20;
const FORM_WIDTH = 54;
const MAX_FORM_WIDTH = 72; // Without a preview beside it.
const DIVIDER_WIDTH = 5;
const MAX_PREVIEW_WIDTH = 66;
const PREVIEW_ROWS = 17; // Enough for a Japanese workbook with three meanings.
const MAX_TOP_ROWS = 3;

export type NewWorkbookLayout = {
  /** Blank rows above the title. */
  topRows: number;
  /** A short terminal drops the blank rows and the heading inside the form. */
  compact: boolean;
  formWidth: number;
  dividerWidth: number;
  /** Zero when the terminal is too narrow for a preview beside the form. */
  previewWidth: number;
  /** Rows of the form and the preview, the same for every language so nothing jumps. */
  rows: number;
};

/** `formRows` are the rows of the form with its blank rows. */
export function newWorkbookLayout(terminalColumns: number, terminalRows: number, formRows: number): NewWorkbookLayout {
  const compact = terminalRows < MIN_FULL_HEIGHT;
  const beside = terminalColumns >= WIDE_TERMINAL;
  const fixedRows = compact ? 2 : 4; // Title, key hints, and a blank row next to each.
  const room = Math.max(1, usableRows(terminalRows) - fixedRows);
  const rows = Math.min(room, beside ? Math.max(formRows, PREVIEW_ROWS) : formRows);
  const available = Math.max(1, terminalColumns - 4);
  return {
    topRows: Math.min(MAX_TOP_ROWS, Math.floor((room - rows) / 4)), compact, rows,
    formWidth: beside ? FORM_WIDTH : Math.min(MAX_FORM_WIDTH, available), dividerWidth: beside ? DIVIDER_WIDTH : 0,
    previewWidth: beside ? Math.min(MAX_PREVIEW_WIDTH, available - FORM_WIDTH - DIVIDER_WIDTH) : 0,
  };
}

const counted = (count: number, name: string): string => `${count || "no"} ${name}${count === 1 ? "" : "s"}`;

/** The Fields row, such as "3 meanings, 9 other fields". */
export function fieldsText({ attributes }: WorkbookSetup): string {
  const active = attributes.fields.filter(isActiveAttribute);
  const meanings = active.filter(({ role }) => role === "meaning").length;
  const others = active.length - meanings;
  return [counted(meanings, "meaning"), ...(others ? [counted(others, "other field")] : [])].join(", ");
}

/** The Tags row, such as "Part of Speech, 11 tags". */
export function tagsText({ tagTypes }: WorkbookSetup): string {
  const tags = counted(tagTypes.reduce((total, type) => total + type.tags.length, 0), "tag");
  return tagTypes.length === 0 ? "None" : `${tagTypes.length === 1 ? tagTypes[0].name : counted(tagTypes.length, "type")}, ${tags}`;
}

/** Joins names that only count up, such as "Example Sentence 1" to "Example Sentence 5". */
function joinNumbered(labels: string[]): string[] {
  const groups: Array<{ name: string; first?: number; last: number }> = [];
  for (const label of labels) {
    const [, name, digits] = /^(.*\S) (\d+)$/.exec(label) ?? [];
    const number = Number(digits), previous = groups.at(-1);
    if (name === undefined) groups.push({ name: label, last: 0 });
    else if (previous?.first !== undefined && previous.name === name && previous.last + 1 === number) previous.last = number;
    else groups.push({ name, first: number, last: number });
  }
  return groups.map(({ name, first, last }) => first === undefined ? name : first === last ? `${name} ${first}` : `${name} ${first}-${last}`);
}

/** A part that every word of the workbook has. */
export type SetupPart = { name: string; note: string; isTag?: boolean };

/** What every word has, in the order of its page. When there is no room for all, the last row counts the rest. */
export function setupParts({ attributes, tagTypes }: WorkbookSetup, maxRows: number): SetupPart[] {
  const active = attributes.fields.filter(isActiveAttribute);
  const labels = (role: string): string[] => active.filter((field) => field.role === role).map(({ label }) => label);
  const parts: SetupPart[] = [
    { name: attributes.vocabularyLabel, note: "the word" },
    ...labels("meaning").map((name, index) => ({ name, note: index ? "meaning" : "primary meaning" })),
    ...joinNumbered(labels("optional")).map((name) => ({ name, note: "" })),
    ...tagTypes.map(({ name, tags }) => ({ name, note: counted(tags.length, "tag"), isTag: true })),
  ];
  return parts.length <= maxRows ? parts : [...parts.slice(0, Math.max(0, maxRows - 1)), { name: `and ${parts.length - maxRows + 1} more`, note: "" }];
}
