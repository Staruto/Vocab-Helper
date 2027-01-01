import { useState } from "react";
import { useInput, type Key } from "ink";
import type { KeyHint } from "../../components/hint-bar.js";
import { rowMarker, SETTING_TABLE_WIDTH, SettingEditRow, SettingList, SettingRow, type SettingLine } from "../../components/setting-rows.js";
import { displayWidth, padLine, truncate } from "../../text-layout.js";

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

type BaseRow = { label: string; detail: string; changed: boolean };
export type SettingRowDefinition = BaseRow & (
  | { kind: "toggle"; value: boolean; /** Names for on and off. */ names?: readonly [on: string, off: string]; onChange: (value: boolean) => void }
  /** `normalize` may throw to reject the edited text. */
  | { kind: "text"; value: string; display: string; normalize: (value: string) => string; onChange: (value: string) => void }
);

/** A section made of labeled rows. Add a setting by adding a row definition. */
export function SettingRowsPanel({ panel, rows }: { panel: SettingsPanel; rows: SettingRowDefinition[] }): JSX.Element {
  const [index, setIndex] = useState(0);
  const [buffer, setBuffer] = useState<string>();
  const [message, setMessage] = useState<PanelMessage>();
  const { width, focused } = panel;
  const selected = rows[index];
  const editing = buffer !== undefined;
  const labelWidth = Math.max(...rows.map(({ label }) => displayWidth(label))) + 3;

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
      if (key.upArrow && index === 0) panel.onTop();
      else setIndex(Math.min(rows.length - 1, index + (key.upArrow ? -1 : 1)));
    } else if (selected.kind === "toggle") {
      if (input === " " || key.return || key.leftArrow || key.rightArrow) { panel.setNotice(); selected.onChange(!selected.value); }
    } else if (key.return) { panel.setNotice(); setBuffer(selected.value); }
  });

  const lines = rows.map((row, rowIndex): SettingLine => {
    const active = focused && rowIndex === index;
    const label = padLine(row.label + (row.changed ? " *" : ""), labelWidth);
    const valueWidth = Math.max(1, width - labelWidth - 4);
    if (active && editing) {
      return { id: row.label, focused: true, element: <SettingEditRow before={label} value={buffer} inputWidth={valueWidth} width={width} inputKey={row.label}
        onChange={(value) => { setBuffer(value); setMessage(undefined); }} /> };
    }
    const value = row.kind === "toggle" ? `‹ ${(row.names ?? ["On", "Off"])[row.value ? 0 : 1]} ›` : truncate(row.display, valueWidth, "middle");
    return { id: row.label, focused: active, element: <SettingRow focused={active} width={Math.min(width, SETTING_TABLE_WIDTH)} cells={[{ text: rowMarker(active) + label }, { text: value }]} /> };
  });
  const hints: KeyHint[] = [...(rows.length > 1 ? [["↑↓ choose", "↑↓"] as const] : []), selected.kind === "toggle" ? selected.names ? "Space change" : "Space toggle" : "Enter edit"];
  return <SettingList lines={lines} detail={message?.text ?? (focused ? selected.detail : "")} danger={message?.error} hints={panelHints(panel, hints, editing)}
    width={width} height={panel.height} maxRows={panel.maxRows} />;
}
