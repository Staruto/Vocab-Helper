import { useState } from "react";
import { useInput, type Key } from "ink";
import type { KeyHint } from "../../components/hint-bar.js";
import { rowMarker, SETTING_TABLE_WIDTH, SettingEditRow, SettingList, SettingRow, type SettingLine } from "../../components/setting-rows.js";
import { displayWidth, padLine, truncate } from "../../text-layout.js";
import { AUXILIARY_TEXT_COLOR } from "../../theme.js";

/** A section's list, for the page of a new workbook to draw. */
export type SettingsStepList = { lines: SettingLine[]; /** About the edit or the delete in progress, or a message. */ note: string; danger?: boolean; hints: readonly KeyHint[] };
/** The page of a new workbook that shows a section. The workbook does not exist yet, so no change waits for a save, and nothing can be lost. */
export type SettingsStep = {
  onPrevious: () => void;
  onNext: () => void;
  /** The keys that leave the page. */
  hints: readonly KeyHint[];
  render: (list: SettingsStepList) => JSX.Element;
};

export type SettingsNotice = { text: string; tone: "error" | "success" | "hint" };

/** What the Settings shell gives each section. */
export type SettingsPanel = {
  width: number;
  height: number;
  /** Rows below the tabs, including the footer. */
  maxRows: number;
  focused: boolean;
  dirty: boolean;
  /** Shows the section as a page of a new workbook. */
  step?: SettingsStep;
  /** Up from the first row. */
  onTop: () => void;
  /** Esc. */
  onBack: () => void;
  save: () => void;
  setNotice: (notice?: SettingsNotice) => void;
};

/** A message inside a section's detail area. */
export type PanelMessage = { text: string; error?: boolean };

const EDIT_HINTS: readonly KeyHint[] = [["Enter keep edit", "Enter keep"], ["Ctrl+U clear", "Ctrl+U"], ["Esc cancel edit", "Esc cancel"]];

/** Adds the keys that work in every section. */
export function panelHints(panel: Pick<SettingsPanel, "focused" | "dirty" | "step">, hints: readonly KeyHint[], editing = false): readonly KeyHint[] {
  if (editing) return EDIT_HINTS;
  if (panel.step) return [...hints, ...panel.step.hints];
  const save: KeyHint[] = panel.dirty ? [["Ctrl+S save", "Ctrl+S"]] : [];
  const tabs: KeyHint[] = ["←→ tabs", ["↓/Enter settings", "↓ settings"]];
  return [...(panel.focused ? hints : tabs), ...save, panel.focused ? ["Esc back to tabs", "Esc"] : ["Esc leave", "Esc"]];
}

/** Handles the keys that work in every section. */
export function handlePanelKey(panel: SettingsPanel, input: string, key: Key): boolean {
  if (key.escape) panel.onBack();
  else if (key.ctrl && input === "s") panel.save();
  else if (panel.step && key.leftArrow) panel.step.onPrevious();
  else if (panel.step && key.rightArrow) panel.step.onNext();
  else return false;
  return true;
}

/** Handles every key while a delete is waiting for an answer. */
export function handleDeleteKey(input: string, key: Key, actions: { confirm: () => void; cancel: () => void }): void {
  if (key.escape || input.toLowerCase() === "n") actions.cancel();
  else if (!key.ctrl && !key.meta && input.toLowerCase() === "y") actions.confirm();
}

export const DELETE_HINTS: readonly KeyHint[] = ["Y delete", "Esc cancel"];

export function wordCount(count: number): string { return `${count} word${count === 1 ? "" : "s"}`; }

/** Handles every key while a row's text is being edited; the input line itself handles typing. */
export function handleEditKey(input: string, key: Key, actions: { commit: () => void; cancel: () => void; clear: () => void; say: (message: PanelMessage) => void }): void {
  if (key.return) actions.commit();
  else if (key.escape) actions.cancel();
  else if (key.ctrl && input === "u") actions.clear();
  else if (key.ctrl && input === "s") actions.say({ text: "Press Enter to keep this edit, then press Ctrl+S." });
}

export function errorText(error: unknown, fallback: string): string {
  return error instanceof Error ? error.message : fallback;
}

/** Whether two values of a setting are different. */
export function differs(left: unknown, right: unknown): boolean { return JSON.stringify(left) !== JSON.stringify(right); }

type BaseRow = {
  /** Heading above the first row of a group. Rows of a group follow each other. */
  group?: string;
  label: string;
  detail: string;
  /** Shows the detail as an error. */
  danger?: boolean;
  changed?: boolean;
  /** Gray, and skipped by the arrow keys, because another setting turns it off. */
  inactive?: boolean;
};
export type SettingRowDefinition = BaseRow & (
  | { kind: "toggle"; value: boolean; /** Names for on and off. */ names?: readonly [on: string, off: string]; onChange: (value: boolean) => void }
  /** `normalize` may throw to reject the edited text. */
  | { kind: "text"; value: string; display: string; normalize: (value: string) => string; onChange: (value: string) => void }
  /** One of several values. */
  | { kind: "choice"; value: string; onStep: (step: -1 | 1) => void }
  /** Something to look at, and what Enter does with it. */
  | { kind: "action"; value: string; /** Beside the value, or before the detail where it does not fit. */ note?: string; color?: string; action?: { hint: string; run: () => void } }
);

function rowValue(row: SettingRowDefinition, width: number): string {
  if (row.kind === "toggle") return `‹ ${(row.names ?? ["On", "Off"])[row.value ? 0 : 1]} ›`;
  if (row.kind === "choice") return `‹ ${row.value} ›`;
  if (row.kind === "text") return truncate(row.display, width, "middle");
  return truncate(noteFits(row, width) ? `${row.value} · ${row.note}` : row.value, width);
}

function noteFits({ value, note }: Extract<SettingRowDefinition, { kind: "action" }>, width: number): boolean {
  return note !== undefined && displayWidth(`${value} · ${note}`) <= width;
}

function rowDetail(row: SettingRowDefinition, width: number): string {
  return row.kind === "action" && row.note && !noteFits(row, width) ? `${row.note} ${row.detail}` : row.detail;
}

function rowHints(row: SettingRowDefinition): KeyHint[] {
  if (row.kind === "toggle") return [row.names ? "Space change" : "Space toggle"];
  if (row.kind === "choice") return ["←→ change"];
  if (row.kind === "text") return ["Enter edit"];
  return row.action ? [`Enter ${row.action.hint}`] : [];
}

/** A section made of labeled rows. Add a setting by adding a row definition. */
export function SettingRowsPanel({ panel, rows }: { panel: SettingsPanel; rows: SettingRowDefinition[] }): JSX.Element {
  const [selectedIndex, setIndex] = useState(0);
  const [buffer, setBuffer] = useState<string>();
  const [message, setMessage] = useState<PanelMessage>();
  const { width, focused } = panel;
  const index = Math.min(selectedIndex, rows.length - 1);
  const selected = rows[index];
  const editing = buffer !== undefined;
  const labelWidth = Math.max(...rows.map(({ label }) => displayWidth(label))) + 3;
  const valueWidth = Math.max(1, width - labelWidth - 4);

  useInput((input, key) => {
    if (!focused) return;
    if (editing && selected.kind === "text") {
      handleEditKey(input, key, {
        commit: () => {
          try {
            selected.onChange(selected.normalize(buffer));
            setBuffer(undefined); setMessage(undefined);
          } catch (error) { setMessage({ text: errorText(error, "Check this value."), error: true }); }
        },
        cancel: () => { setBuffer(undefined); setMessage(undefined); },
        clear: () => { setBuffer(""); setMessage(undefined); },
        say: setMessage,
      });
      return;
    }
    if (handlePanelKey(panel, input, key)) return;
    if (key.upArrow || key.downArrow) {
      panel.setNotice();
      const step = key.upArrow ? -1 : 1;
      let next = index + step;
      while (rows[next]?.inactive) next += step;
      if (rows[next]) setIndex(next);
      else if (key.upArrow) panel.onTop();
    } else if (selected.kind === "toggle" || selected.kind === "choice") {
      if (input !== " " && !key.return && !key.leftArrow && !key.rightArrow) return;
      panel.setNotice();
      if (selected.kind === "toggle") selected.onChange(!selected.value);
      else selected.onStep(key.leftArrow ? -1 : 1);
    } else if (key.return) {
      panel.setNotice();
      if (selected.kind === "text") setBuffer(selected.value);
      else selected.action?.run();
    }
  });

  const tableWidth = Math.min(width, SETTING_TABLE_WIDTH);
  const lines = rows.flatMap((row, rowIndex): SettingLine[] => {
    const active = focused && rowIndex === index;
    const id = `${row.group ?? ""}/${row.label}`;
    const heading: SettingLine[] = row.group !== undefined && row.group !== rows[rowIndex - 1]?.group ? [
      { id: `space-${row.group}`, spacer: true },
      { id: `heading-${row.group}`, element: <SettingRow width={tableWidth} cells={[{ text: `  ${row.group}`, color: AUXILIARY_TEXT_COLOR }]} /> },
    ] : [];
    const label = padLine(row.label + (row.changed ? " *" : ""), labelWidth);
    if (active && editing) {
      return [...heading, { id, focused: true, element: <SettingEditRow before={label} value={buffer} inputWidth={valueWidth} width={width} inputKey={id}
        onChange={(value) => { setBuffer(value); setMessage(undefined); }} /> }];
    }
    const color = row.inactive ? AUXILIARY_TEXT_COLOR : undefined;
    return [...heading, { id, focused: active, element: <SettingRow focused={active} width={tableWidth} cells={[
      { text: rowMarker(active) + label, color }, { text: rowValue(row, valueWidth), color: color ?? (row.kind === "action" ? row.color : undefined) },
    ]} /> }];
  });
  const hints: KeyHint[] = [...(rows.length > 1 ? [["↑↓ choose", "↑↓"] as const] : []), ...rowHints(selected)];
  return <SettingList lines={lines} detail={message?.text ?? (focused ? rowDetail(selected, valueWidth) : "")} danger={message?.error ?? (focused && selected.danger)} hints={panelHints(panel, hints, editing)}
    width={width} height={panel.height} maxRows={panel.maxRows} />;
}
