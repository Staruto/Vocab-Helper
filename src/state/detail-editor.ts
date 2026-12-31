import type { EntryRow, EntryUpdateOptions, ImportEntryInput, TagType, WorkbookRow } from "../data/db.js";
import { formatImportIssue, recordFields, type RecordContent } from "../domain/import.js";
import { compareEntryText, formatEntryText, readEntryText, setEntryTextTags, type EntryTextChanges, type EntryTextContext } from "../domain/entry-text.js";

export const DETAIL_EXIT_CHOICES = [
  { label: "Save Changes (Preserve Test Data)", action: "save", preserveTestData: true },
  { label: "Save Changes (Reset Test Data)", action: "save", preserveTestData: false },
  { label: "Discard Changes", action: "discard" },
  { label: "Continue Editing", action: "continue" },
] as const;

const ADD_EXIT_CHOICES = [
  { label: "Save Changes", action: "save", preserveTestData: false },
  { label: "Discard Changes", action: "discard" },
  { label: "Continue Editing", action: "continue" },
] as const;

export function detailExitChoices(state: DetailEditorState) {
  return state.original ? DETAIL_EXIT_CHOICES : ADD_EXIT_CHOICES;
}

export type DetailEditorState = {
  mode: "view" | "edit" | "tags" | "confirm" | "cancelled";
  original: EntryRow | null;
  /** The draft: a line for each field, in the format that an import reads. */
  text: string;
  /** The text of the saved word, which tells what the draft changes. */
  savedText: string;
  /** Where the caret is, as an offset into the text. */
  cursor: number;
  exitChoice: number;
  picker: { type: TagType; cursor: number; tagIds: number[] } | null;
  error: string;
};

export type DetailEditorAction =
  | { type: "begin" }
  | { type: "change"; text: string; cursor: number }
  | { type: "openTags"; tagType: TagType }
  | { type: "move"; delta: number }
  | { type: "toggleTag" }
  | { type: "acceptTags" }
  | { type: "cancelTags" }
  | { type: "exit"; /** Saving would repeat a saved word, so the choice starts on going back to the draft. */ repeated?: boolean }
  | { type: "moveChoice"; delta: number }
  | { type: "continue" }
  | { type: "discard" };

function startEditor(original: EntryRow | null, editing: boolean, context: EntryTextContext): DetailEditorState {
  const text = formatEntryText(original, context);
  const firstLineEnd = text.indexOf("\n");
  return { mode: editing ? "edit" : "view", original, text, savedText: text, cursor: firstLineEnd < 0 ? text.length : firstLineEnd, exitChoice: 0, picker: null, error: "" };
}

export function createDetailEditor(entry: EntryRow, context: EntryTextContext, editing = false): DetailEditorState { return startEditor(entry, editing, context); }

export function createAddDetailEditor(context: EntryTextContext): DetailEditorState { return startEditor(null, true, context); }

function leaveEditor(state: DetailEditorState, context: EntryTextContext): DetailEditorState {
  return state.original ? createDetailEditor(state.original, context) : { ...state, mode: "cancelled", picker: null };
}

export type DetailDraft = EntryTextChanges & {
  content: RecordContent;
  /** What saving would refuse or leave out, or an empty text. A word that is still missing is only reported when saving. */
  problem: string;
  hasChanges: boolean;
  /** Whether every field has its line. */
  complete: boolean;
};

export function readDetailDraft({ text, savedText }: Pick<DetailEditorState, "text" | "savedText">, context: EntryTextContext): DetailDraft {
  const content = readEntryText(text, context);
  const changes = compareEntryText(readEntryText(savedText, context), content, context);
  const issue = content.issues.find(({ kind }) => kind === "invalid") ?? content.issues[0];
  const severalWords = issue?.kind === "invalid" && content.issues.some(({ message }) => message === `field "${context.workbook.vocabularyLabel}" appears more than once`);
  const problem = severalWords ? "This page takes one word. Use /import paste for several." : issue ? `${formatImportIssue(issue)}${issue.kind === "invalid" ? "" : ", which is left out"}` : "";
  return { ...changes, content, problem, hasChanges: changes.changed.length + changes.cleared.length > 0 || (Boolean(issue) && text !== savedText), complete: content.fields.size === recordFields(context.workbook, context.tagTypes).length };
}

function acceptTags(state: DetailEditorState, context: EntryTextContext): DetailEditorState {
  if (!state.picker) return state;
  return { ...state, ...setEntryTextTags(state.text, state.picker.type, state.picker.tagIds, context), mode: "edit", picker: null };
}

export function updateDetailEditor(state: DetailEditorState, action: DetailEditorAction, context: EntryTextContext): DetailEditorState {
  if (action.type === "begin" && state.mode === "view" && state.original) return createDetailEditor(state.original, context, true);
  if (action.type === "continue" && state.mode === "confirm") return { ...state, mode: "edit", error: "" };
  if (action.type === "discard" && state.mode === "confirm") return leaveEditor(state, context);
  if (action.type === "moveChoice" && state.mode === "confirm") return { ...state, exitChoice: (state.exitChoice + action.delta + detailExitChoices(state).length) % detailExitChoices(state).length };
  if (action.type === "exit" && (state.mode === "edit" || state.mode === "tags")) {
    const staged = state.mode === "tags" ? acceptTags(state, context) : state;
    const draft = readDetailDraft(staged, context);
    if (!draft.hasChanges) return leaveEditor(state, context);
    const goBack = action.repeated || Boolean(draft.problem);
    return { ...staged, mode: "confirm", exitChoice: goBack ? detailExitChoices(staged).findIndex((choice) => choice.action === "continue") : 0, error: "" };
  }
  if (state.mode === "tags" && state.picker) {
    const { picker } = state;
    const { tags } = picker.type;
    if (action.type === "move") return { ...state, picker: { ...picker, cursor: Math.max(0, Math.min(Math.max(0, tags.length - 1), picker.cursor + action.delta)) } };
    if (action.type === "toggleTag") {
      const tag = tags[picker.cursor];
      if (!tag) return state;
      const tagIds = picker.tagIds.includes(tag.id) ? picker.tagIds.filter((id) => id !== tag.id) : [...picker.tagIds, tag.id];
      return { ...state, picker: { ...picker, tagIds } };
    }
    if (action.type === "acceptTags") return acceptTags(state, context);
    if (action.type === "cancelTags") return { ...state, mode: "edit", picker: null };
    return state;
  }
  if (state.mode !== "edit") return state;
  if (action.type === "openTags") {
    const ids = new Set(action.tagType.tags.map((tag) => tag.id));
    return { ...state, mode: "tags", error: "", picker: { type: action.tagType, cursor: 0, tagIds: readEntryText(state.text, context).tagIds.filter((id) => ids.has(id)) } };
  }
  if (action.type !== "change") return state;
  return { ...state, text: action.text, cursor: action.cursor, error: action.text === state.text ? state.error : "" };
}

// The only persistence boundary: a draft cannot be written before exit confirmation.
export function saveDetailEditor(state: DetailEditorState, context: EntryTextContext, write: (draft: ImportEntryInput, options: EntryUpdateOptions) => EntryRow): DetailEditorState {
  const choice = detailExitChoices(state)[state.exitChoice];
  if (state.mode !== "confirm" || choice?.action !== "save") return state;
  const { content: { issues, fields: _, ...entry }, problem } = readDetailDraft(state, context);
  if (issues.some(({ kind }) => kind === "invalid")) return { ...state, mode: "edit", error: problem };
  if (!entry.vocabulary) return { ...state, mode: "edit", error: "Vocabulary is required." };
  try {
    return createDetailEditor(write({ ...entry, attributes: { ...state.original?.attributes, ...entry.attributes } }, { preserveTestData: choice.preserveTestData }), context);
  } catch (caught) {
    return { ...state, mode: "edit", error: caught instanceof Error ? caught.message : "Could not save vocabulary changes." };
  }
}

type DetailKey = { ctrl?: boolean; escape?: boolean; upArrow?: boolean; downArrow?: boolean; leftArrow?: boolean; rightArrow?: boolean; return?: boolean };

export function detailEditorKeyAction(mode: DetailEditorState["mode"], input: string, key: DetailKey): DetailEditorAction | "confirmChoice" | null {
  if (mode === "cancelled") return null;
  if (mode === "view") return key.ctrl && input.toLowerCase() === "e" ? { type: "begin" } : null;
  if (mode === "confirm") {
    if (key.escape) return { type: "continue" };
    if (key.upArrow || key.downArrow) return { type: "moveChoice", delta: key.upArrow ? -1 : 1 };
    return key.return ? "confirmChoice" : null;
  }
  if (key.ctrl && input.toLowerCase() === "s") return { type: "exit" };
  if (key.escape) return { type: mode === "tags" ? "cancelTags" : "exit" };
  if (mode === "edit") return null; // Everything else goes to the text editor.
  if (key.upArrow || key.downArrow) return { type: "move", delta: key.upArrow ? -1 : 1 };
  if (key.return) return { type: "acceptTags" };
  if (input === " " && !key.ctrl) return { type: "toggleTag" };
  return null;
}
