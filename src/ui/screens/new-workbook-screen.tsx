import { useMemo, useState } from "react";
import { Box, Text, useInput } from "ink";
import type { NewWorkbookSettings, WorkbookConfigurationInput } from "../../data/db.js";
import { copiedSetup, defaultSetup, hasLanguage, setupConfiguration, WORKBOOK_LANGUAGES, type WorkbookSetup } from "../../domain/workbook-setup.js";
import { ChoiceRow } from "../components/choice-row.js";
import { EntryPageRow } from "../components/entry-details.js";
import { HintBar, type KeyHint } from "../components/hint-bar.js";
import { PageTitle } from "../components/page-title.js";
import { BlankRows, CenteredRow } from "../components/practice-question.js";
import { rowMarker, SettingEditRow, SettingRow } from "../components/setting-rows.js";
import { SetupPreview } from "../components/setup-preview.js";
import { fieldsText, newWorkbookLayout, tagsText } from "../display/new-workbook-display.js";
import { parseDailyGoalInput } from "../display/workbook-display.js";
import { backend } from "../services.js";
import { displayWidth, padLine, truncate, wrapSpans } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, DANGER_COLOR, SELECTED_TEXT_COLOR, TABLE_LINE_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { usableRows } from "../viewport.js";
import { AttributeSettings } from "./settings/attribute-settings-screen.js";
import { errorText, type SettingsPanel } from "./settings/settings-panel.js";
import { TagSettings } from "./settings/tag-settings-screen.js";

type FormRow = "name" | "language" | "copy" | "fields" | "tags" | "goal" | "create";
const LABELS: Record<FormRow, string> = { name: "Name", language: "Language", copy: "Copy setup", fields: "Fields", tags: "Tags", goal: "Daily goal", create: "Create" };
const LABEL_WIDTH = 15;
const MARKER_WIDTH = rowMarker(false).length;
const DETAIL_ROWS = 2;
const EXTRA_FORM_ROWS = 4 + DETAIL_ROWS; // Two blank rows, the heading, the rule, and the line about the row.

/** One page with everything a new workbook needs. Only the name is missing: the rest comes from the language, or from another workbook. */
export function NewWorkbookScreen({ onCreate, onCancel, onQuit }: {
  /** Throws when the workbook cannot be created. */
  onCreate: (input: WorkbookConfigurationInput, settings: NewWorkbookSettings) => void; onCancel: () => void; onQuit: () => void;
}): JSX.Element {
  const { width, height } = useTerminalSize();
  const [workbooks] = useState(() => {
    // The workbook that was open last comes first, because the new one is most likely to resemble it.
    const currentId = backend.getCurrentWorkbookId();
    return backend.listWorkbooks().sort((left, right) => Number(right.id === currentId) - Number(left.id === currentId));
  });
  const [name, setName] = useState("");
  const [languageIndex, setLanguageIndex] = useState(() => Math.max(0, WORKBOOK_LANGUAGES.findIndex((language) => workbooks[0] && hasLanguage(workbooks[0], language))));
  const [copyIndex, setCopyIndex] = useState(0);
  /** Changed setups, by the language and workbook they started from, so trying another one loses nothing. */
  const [changes, setChanges] = useState<Record<string, WorkbookSetup>>({});
  const [row, setRow] = useState<FormRow>("name");
  const [page, setPage] = useState<"form" | "fields" | "tags" | "leave">("form");
  const [leaves, setLeaves] = useState(false);
  const [error, setError] = useState("");

  const language = WORKBOOK_LANGUAGES[languageIndex];
  const sources = workbooks.filter((workbook) => hasLanguage(workbook, language));
  const source = sources.at(copyIndex) ?? null; // After the last workbook comes "None".
  const setupKey = `${languageIndex}/${source?.id ?? "none"}`;
  const initialSetup = useMemo(() => source ? copiedSetup(source, backend.listTagTypes(source.id)) : defaultSetup(language), [setupKey]);
  const setup = changes[setupKey] ?? initialSetup;
  const changeSetup = (change: Partial<WorkbookSetup>): void => { setError(""); setChanges({ ...changes, [setupKey]: { ...setup, ...change } }); };
  const rows: FormRow[] = ["name", "language", ...(sources.length ? ["copy" as const] : []), "fields", "tags", "goal", "create"];

  function create(): void {
    setPage("form");
    if (!name.trim()) { setRow("name"); setError("Type a name first."); return; }
    let dailyGoal: number | null;
    try { dailyGoal = parseDailyGoalInput(setup.goal); }
    catch (caught) { setRow("goal"); setError(errorText(caught, "Check the daily goal.")); return; }
    try { onCreate(setupConfiguration(name.trim(), language, setup), { dailyGoal, copyFrom: source?.id }); }
    catch (caught) { setError(errorText(caught, "Could not create the workbook.")); }
  }
  function leave(): void {
    if (!name.trim() && !Object.keys(changes).length) onCancel();
    else { setLeaves(false); setPage("leave"); }
  }
  function move(step: 1 | -1): void { setRow(rows[(rows.indexOf(row) + step + rows.length) % rows.length]); setError(""); }
  function confirmRow(): void {
    if (row === "create") create();
    else if (row === "fields" || row === "tags") setPage(row);
    else { setRow(row === "name" ? "language" : row === "language" && sources.length ? "copy" : "create"); setError(""); }
  }
  function step(direction: 1 | -1): void {
    if (row === "language") { setLanguageIndex((languageIndex + direction + WORKBOOK_LANGUAGES.length) % WORKBOOK_LANGUAGES.length); setCopyIndex(0); }
    else if (row === "copy") setCopyIndex((copyIndex + direction + sources.length + 1) % (sources.length + 1));
  }

  useInput((input, key) => {
    if (key.ctrl && input === "c") { onQuit(); return; }
    if (page === "leave") {
      if (key.escape || (key.return && !leaves)) setPage("form");
      else if (key.return) onCancel();
      else if (key.upArrow || key.downArrow) setLeaves(!leaves);
      return;
    }
    if (page !== "form") return; // The open list handles its own keys.
    if (key.escape) leave();
    else if (key.ctrl && input === "s") create();
    else if (key.return) confirmRow();
    else if (key.upArrow || key.downArrow) move(key.upArrow ? -1 : 1);
    else if (key.ctrl && input === "u" && row === "name") setName("");
    else if (key.ctrl && input === "u" && row === "goal") changeSetup({ goal: "" });
    else if (key.leftArrow) step(-1);
    else if (key.rightArrow || input === " ") step(1);
  });

  if (page === "fields" || page === "tags") {
    const panel: SettingsPanel = { width, height, maxRows: usableRows(height) - 2, focused: true, dirty: false, creating: true, onTop: () => {}, onBack: () => setPage("form"), save: create, setNotice: () => {} };
    return <Box flexDirection="column">
      <PageTitle text={`New workbook - ${LABELS[page]}`} width={width} />
      <Text>{" "}</Text>
      {page === "fields"
        ? <AttributeSettings panel={panel} draft={setup.attributes} wordsWithField={() => 0} onChange={(attributes) => changeSetup({ attributes })} />
        : <TagSettings panel={panel} types={setup.tagTypes} wordsWithTags={() => 0} onChange={(tagTypes) => changeSetup({ tagTypes })} />}
    </Box>;
  }

  const hasCopyRow = workbooks.length > 0;
  const formRows = rows.length + (hasCopyRow && !sources.length ? 1 : 0) + EXTRA_FORM_ROWS;
  const layout = newWorkbookLayout(width, height, formRows);
  const { compact, formWidth, previewWidth, dividerWidth } = layout;
  const blank = compact ? null : <Text>{" "}</Text>;
  const title = <><BlankRows count={layout.topRows} /><PageTitle text="New workbook" width={width} />{blank}</>;

  if (page === "leave") return <Box flexDirection="column">
    {title}
    <CenteredRow spans={[{ text: "Leave without creating it?", color: SELECTED_TEXT_COLOR, bold: true }]} width={width} />
    <CenteredRow spans={[{ text: truncate(name.trim() ? `${name.trim()} and its setup won't be saved.` : "Your changes won't be saved.", formWidth), color: "white" }]} width={width} />
    <Text>{" "}</Text>
    <Box width={width} justifyContent="center"><Box width={formWidth} flexDirection="column">
      <ChoiceRow text="Continue" selected={!leaves} width={formWidth} color="white" />
      <ChoiceRow text="Leave" selected={leaves} width={formWidth} color="white" />
      <Text>{" "}</Text>
      <HintBar hints={[["↑↓ choose", "↑↓"], "Enter confirm", "Esc continue"]} width={formWidth} />
    </Box></Box>
  </Box>;

  const isTaken = workbooks.some((workbook) => workbook.name.toLocaleLowerCase() === name.trim().toLocaleLowerCase());
  const details: Record<FormRow, string> = {
    name: isTaken ? "You already have a workbook with this name." : "Shown in the menu, such as a level or a topic.",
    language: "Gives the workbook its fields and tags. It can't be changed later.",
    copy: source ? "Copies its fields, tags and settings, but not its words or its progress." : `Starts with the usual fields and tags${language.code ? ` for ${language.name}` : ""}.`,
    fields: "Rename, add, show or hide what every word has.",
    tags: "Rename, add or delete tags and their types.",
    goal: "Words to practice each day. Leave it empty for no goal.",
    create: "Everything but the language can be changed later, in Settings.",
  };
  const detailColor = error ? DANGER_COLOR : row === "name" && isTaken ? YELLOW_TIER_COLOR : AUXILIARY_TEXT_COLOR;
  const detailLines = wrapSpans([{ text: error || details[row], color: detailColor }], Math.max(1, formWidth - MARKER_WIDTH));

  const valueWidth = Math.max(1, formWidth - MARKER_WIDTH - LABEL_WIDTH);
  const label = (id: FormRow): string => padLine(LABELS[id], LABEL_WIDTH);
  function valueRow(id: FormRow, value: string, note = ""): JSX.Element {
    const focused = row === id;
    return <SettingRow focused={focused} width={formWidth} cells={[{ text: rowMarker(focused) + label(id) }, { text: truncate(value, valueWidth), color: value ? undefined : AUXILIARY_TEXT_COLOR }, { text: note, color: AUXILIARY_TEXT_COLOR }]} />;
  }
  function choiceRow(id: FormRow, value: string, index: number, count: number): JSX.Element {
    const position = `   ${index + 1} of ${count}`;
    return valueRow(id, `‹ ${truncate(value, valueWidth - 4 - position.length)} ›`, row === id ? position : "");
  }
  const goalNote = (goal: string): string => goal ? ` word${goal === "1" ? "" : "s"} per day` : "";

  const hints: KeyHint[] = [
    ["↑↓ choose", "↑↓"], ...(row === "language" || row === "copy" ? [["←→ change", "←→"] as const] : []),
    row === "create" ? "Enter create" : row === "fields" || row === "tags" ? "Enter open" : "Enter next",
    ...(row === "create" ? [] : ["Ctrl+S create"]), "Esc cancel",
  ];
  return <Box flexDirection="column">
    {title}
    <Box width={width} justifyContent="center"><Box width={formWidth + dividerWidth + previewWidth} flexDirection="column">
      <Box height={layout.rows}>
        <Box width={formWidth} flexDirection="column">
          {row === "name" ? <SettingEditRow before={label("name")} value={name} onChange={(value) => { setName(value); setError(""); }} inputWidth={valueWidth} width={formWidth} inputKey="new-workbook-name" />
            : valueRow("name", name)}
          {choiceRow("language", language.name, languageIndex, WORKBOOK_LANGUAGES.length)}
          {sources.length ? choiceRow("copy", source?.name ?? "None", copyIndex, sources.length + 1)
            : hasCopyRow ? <SettingRow width={formWidth} cells={[{ text: rowMarker(false) + label("copy") + "Nothing to copy yet", color: AUXILIARY_TEXT_COLOR }]} /> : null}
          {blank}
          {compact ? null : <Text color={AUXILIARY_TEXT_COLOR} wrap="truncate-end">{rowMarker(false)}{source ? `Copied from ${source.name}` : "Filled in for you"}</Text>}
          {valueRow("fields", fieldsText(setup))}
          {valueRow("tags", tagsText(setup))}
          {row === "goal" ? <SettingEditRow before={label("goal")} value={setup.goal} onChange={(goal) => changeSetup({ goal })} placeholder="No goal" after={goalNote(setup.goal)}
            inputWidth={Math.min(valueWidth, setup.goal ? displayWidth(setup.goal) + 1 : valueWidth)} width={formWidth} inputKey="new-workbook-goal" />
            : valueRow("goal", setup.goal || "No goal", goalNote(setup.goal))}
          <Text color={TABLE_LINE_COLOR}>{" ".repeat(MARKER_WIDTH)}{"─".repeat(Math.max(0, formWidth - MARKER_WIDTH))}</Text>
          <SettingRow focused={row === "create"} width={formWidth} cells={[{ text: rowMarker(row === "create") + LABELS.create, color: ACCENT_COLOR }, { text: "   and open it, ready for /import or /add", color: AUXILIARY_TEXT_COLOR }]} />
          {blank}
          <Box marginLeft={MARKER_WIDTH} flexDirection="column">{Array.from({ length: DETAIL_ROWS }, (_, index) => <EntryPageRow key={index} spans={detailLines[index] ?? []} />)}</Box>
        </Box>
        {previewWidth ? <>
          <Box width={dividerWidth} paddingLeft={2}><Text color={TABLE_LINE_COLOR}>{Array.from({ length: layout.rows }, () => "│").join("\n")}</Text></Box>
          <Box width={previewWidth} flexDirection="column"><SetupPreview setup={setup} width={previewWidth} rows={layout.rows} /></Box>
        </> : null}
      </Box>
      {blank}
      <HintBar hints={hints} width={formWidth + dividerWidth + previewWidth} indent={MARKER_WIDTH} />
    </Box></Box>
  </Box>;
}
