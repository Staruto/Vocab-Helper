import { isActiveAttribute } from "../../domain/attributes.js";
import type { WorkbookSetup } from "../../domain/workbook-setup.js";
import { displayWidth, truncate } from "../text-layout.js";
import { usableRows } from "../viewport.js";

/** The pages of a new workbook, in their order. */
export const SETUP_STEPS = ["Name", "Language", "Copy", "Meanings", "Fields", "Tags", "Create"] as const;
export type SetupStep = (typeof SETUP_STEPS)[number];

const WIDE_TERMINAL = 110;
const TRAIL_WIDTH = 76; // With every page checked.
const MIN_FULL_HEIGHT = 20;
const TALL_TERMINAL = 40;
const LIST_WIDTH = 58;
const MAX_LIST_WIDTH = 62; // Without a preview beside it.
const DIVIDER_WIDTH = 5;
const MAX_PREVIEW_WIDTH = 66;
const LIST_ROWS = 13;
const TALL_LIST_ROWS = 18;
const MAX_TOP_ROWS = 3;
export const HINT_ROWS = 2;

export type NewWorkbookLayout = {
  /** Blank rows above the title. */
  topRows: number;
  /** Blank rows below the trail of pages. */
  gapRows: number;
  /** A short terminal drops the blank rows and the line below the question. */
  compact: boolean;
  /** Columns left of the page. */
  left: number;
  /** Width of the question and its list. */
  listWidth: number;
  /** Rows of the list, the same on every page so nothing jumps. */
  listRows: number;
  /** Rows of the note below the list. */
  noteRows: number;
  /** Rows from the question to the note. */
  rows: number;
  dividerWidth: number;
  /** Zero when the terminal is too narrow for a preview beside the list. */
  previewWidth: number;
  /** Whether the names of all pages fit under the title. */
  showTrail: boolean;
};

export function newWorkbookLayout(terminalColumns: number, terminalRows: number): NewWorkbookLayout {
  const compact = terminalRows < MIN_FULL_HEIGHT;
  const beside = terminalColumns >= WIDE_TERMINAL;
  const available = Math.max(1, terminalColumns - 4);
  const listWidth = beside ? LIST_WIDTH : Math.min(MAX_LIST_WIDTH, available);
  const dividerWidth = beside ? DIVIDER_WIDTH : 0;
  const previewWidth = beside ? Math.min(MAX_PREVIEW_WIDTH, available - LIST_WIDTH - DIVIDER_WIDTH) : 0;
  const noteRows = compact ? 1 : 2;
  const aroundList = (compact ? 1 : 3) + 1 + noteRows; // The question, and the row that tells if the list goes on.
  const room = usableRows(terminalRows) - (compact ? 2 : 4) - aroundList - HINT_ROWS;
  const listRows = Math.max(1, Math.min(room, terminalRows >= TALL_TERMINAL ? TALL_LIST_ROWS : LIST_ROWS));
  const spare = Math.max(0, room - listRows);
  const topRows = Math.min(MAX_TOP_ROWS, Math.floor(spare / 2));
  return {
    compact, topRows, gapRows: compact ? 0 : spare > topRows ? 2 : 1, listWidth, listRows, noteRows, rows: aroundList + listRows, dividerWidth, previewWidth,
    left: Math.floor((terminalColumns - listWidth - dividerWidth - previewWidth) / 2), showTrail: terminalColumns >= TRAIL_WIDTH,
  };
}

const tagCount = (types: WorkbookSetup["tagTypes"]): number => types.reduce((total, type) => total + type.tags.length, 0);
const counted = (count: number, name: string): string => `${count || "no"} ${name}${count === 1 ? "" : "s"}`;

/** As many names as fit, and a count of the others, such as "Kana, Example Sentence 1-5, +3". */
export function namesText(names: string[], width: number): string {
  for (let count = names.length; count > 0; count--) {
    const text = [...names.slice(0, count), ...(count < names.length ? [`+${names.length - count}`] : [])].join(", ");
    if (displayWidth(text) <= width) return text;
  }
  return names.length ? truncate(names.join(", "), width) : "None";
}

/** The names of the meanings or of the other fields that are active. */
export function activeLabels({ attributes }: WorkbookSetup, role: "meaning" | "optional"): string[] {
  return joinNumbered(attributes.fields.filter((field) => field.role === role && isActiveAttribute(field)).map(({ label }) => label));
}

/** The size of a setup, such as "3 meanings, 11 tags, 30 a day". */
export function setupSummary({ attributes, tagTypes, goal }: WorkbookSetup): string {
  const meanings = attributes.fields.filter(({ role }) => role === "meaning").length;
  return [counted(meanings, "meaning"), counted(tagCount(tagTypes), "tag"), ...(goal ? [`${goal} a day`] : [])].join(", ");
}

/** The tags of a workbook, such as "Part of Speech, 11 tags". */
export function tagsText({ tagTypes }: WorkbookSetup): string {
  const tags = counted(tagCount(tagTypes), "tag");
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
export function setupParts(setup: WorkbookSetup, maxRows: number): SetupPart[] {
  const { attributes, tagTypes } = setup;
  const parts: SetupPart[] = [
    { name: attributes.vocabularyLabel, note: "the word" },
    ...activeLabels(setup, "meaning").map((name, index) => ({ name, note: index ? "meaning" : "primary meaning" })),
    ...activeLabels(setup, "optional").map((name) => ({ name, note: "" })),
    ...tagTypes.map(({ name, tags }) => ({ name, note: counted(tags.length, "tag"), isTag: true })),
  ];
  return parts.length <= maxRows ? parts : [...parts.slice(0, Math.max(0, maxRows - 1)), { name: `and ${parts.length - maxRows + 1} more`, note: "" }];
}
