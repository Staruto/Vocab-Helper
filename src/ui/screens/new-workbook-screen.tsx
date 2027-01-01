import { useMemo, useState } from "react";
import { Text, useInput, type Key } from "ink";
import type { NewWorkbookSettings, WorkbookConfigurationInput } from "../../data/db.js";
import { copiedSetup, defaultSetup, hasLanguage, setupConfiguration, WORKBOOK_LANGUAGES, type WorkbookSetup } from "../../domain/workbook-setup.js";
import type { KeyHint } from "../components/hint-bar.js";
import { rowMarker, SettingEditRow, SettingRow, type SettingCell, type SettingLine } from "../components/setting-rows.js";
import { SetupPreview } from "../components/setup-preview.js";
import { SetupStepPage } from "../components/setup-step-page.js";
import { activeLabels, namesText, newWorkbookLayout, SETUP_STEPS, setupSummary, tagsText, type SetupStep } from "../display/new-workbook-display.js";
import { parseDailyGoalInput } from "../display/workbook-display.js";
import { backend } from "../services.js";
import { padLine, truncate } from "../text-layout.js";
import { ACCENT_COLOR, AUXILIARY_TEXT_COLOR, DANGER_COLOR, TABLE_LINE_COLOR, YELLOW_TIER_COLOR } from "../theme.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { AttributeSettings } from "./settings/attribute-settings-screen.js";
import { errorText, handleEditKey, panelHints, wordCount, type SettingsPanel, type SettingsStepList } from "./settings/settings-panel.js";
import { TagSettings } from "./settings/tag-settings-screen.js";

const [NAME, LANGUAGE, COPY, MEANINGS, FIELDS, TAGS, CREATE] = SETUP_STEPS.keys();
const QUESTIONS: Record<SetupStep, readonly [question: string, about: string]> = {
  Name: ["What is the workbook called?", "Its name in the menu, such as a level or a topic."],
  Language: ["Which language are the words in?", "It sets the fields and tags, and can't change later."],
  Copy: ["Copy the setup of a workbook?", "You can still change everything on the next pages."],
  Meanings: ["Which meanings does each word have?", "The first one is the main one in tests."],
  Fields: ["Which fields does each word have?", "Turn off what you don't need, or add your own."],
  Tags: ["Which tags can a word have?", "Tags sort your words, such as verbs and nouns."],
  Create: ["", "Everything but the language can change later."],
};
/** The rows above "Create" on the last page: one for each page before it, which Enter opens again, and the daily goal. */
const SUMMARY = [...SETUP_STEPS.slice(0, CREATE), "Daily goal"];
const GOAL_ROW = SUMMARY.length - 1, CREATE_ROW = SUMMARY.length;
const NAME_WIDTH = 24, LABEL_WIDTH = 15;
const MARKER_WIDTH = rowMarker(false).length;

type Note = { text: string; color: string };

/** One question per page. Only the name is missing at first: the rest comes from the language, or from another workbook. */
export function NewWorkbookScreen({ onCreate, onCancel, onQuit }: {
  /** Throws when the workbook cannot be created. */
  onCreate: (input: WorkbookConfigurationInput, settings: NewWorkbookSettings) => void; onCancel: () => void; onQuit: () => void;
}): JSX.Element {
  const { width, height } = useTerminalSize();
  const [workbooks] = useState(() => backend.listWorkbooks());
  const [recentFirst] = useState(() => {
    // The new workbook is most likely to resemble the one that was open last.
    const currentId = backend.getCurrentWorkbookId();
    return [...workbooks].sort((left, right) => Number(right.id === currentId) - Number(left.id === currentId));
  });
  const [step, setStep] = useState(NAME);
  /** The pages before this one have been passed. */
  const [reached, setReached] = useState(NAME);
  const [name, setName] = useState("");
  const [languageIndex, setLanguageIndex] = useState(() => Math.max(0, WORKBOOK_LANGUAGES.findIndex((candidate) => recentFirst[0] && hasLanguage(recentFirst[0], candidate))));
  /** The choice on the Copy page, for each language. */
  const [copyIndexes, setCopyIndexes] = useState<Record<number, number>>({});
  /** Changed setups, by the language and workbook they started from, so trying another one loses nothing. */
  const [changes, setChanges] = useState<Record<string, WorkbookSetup>>({});
  const [summaryRow, setSummaryRow] = useState(CREATE_ROW);
  const [goalEdit, setGoalEdit] = useState<string>();
  /** Whether "Leave" is selected, while the page asks. */
  const [leaving, setLeaving] = useState<boolean>();
  const [message, setMessage] = useState<Note>();

  const language = WORKBOOK_LANGUAGES[languageIndex];
  const sources = recentFirst.filter((workbook) => hasLanguage(workbook, language));
  const copyIndex = copyIndexes[languageIndex] ?? 0;
  const source = sources.at(copyIndex) ?? null; // After the last workbook comes "Don't copy".
  const setupKey = `${languageIndex}/${source?.id ?? "none"}`;
  /** What each choice on the Copy page starts with. */
  const startingSetups = useMemo(() => [...sources.map((workbook) => copiedSetup(workbook, backend.listTagTypes(workbook.id))), defaultSetup(language)], [languageIndex]);
  const initialSetup = startingSetups[copyIndex];
  const setup = changes[setupKey] ?? initialSetup;
  const changeSetup = (change: Partial<WorkbookSetup>): void => setChanges({ ...changes, [setupKey]: { ...setup, ...change } });
  const fail = (text: string): void => setMessage({ text, color: DANGER_COLOR });

  /** Opens a page. The Copy page is passed by while there is nothing to copy. */
  function open(target: number): void {
    const skips = target === COPY && !sources.length;
    if (skips && step === CREATE) { setMessage({ text: `You have no ${language.name} workbook to copy yet.`, color: YELLOW_TIER_COLOR }); return; }
    const next = skips ? (target > step ? MEANINGS : LANGUAGE) : target;
    if (next > NAME && !name.trim()) { setStep(NAME); fail("Type a name first."); return; }
    setStep(next); setReached(Math.max(reached, next)); setSummaryRow(CREATE_ROW); setMessage(undefined);
  }
  function create(): void {
    try { onCreate(setupConfiguration(name.trim(), language, setup), { dailyGoal: parseDailyGoalInput(setup.goal), copyFrom: source?.id }); }
    catch (caught) { fail(errorText(caught, "Could not create the workbook.")); }
  }
  const finish = (): void => { if (step === CREATE) create(); else open(CREATE); };
  const leave = (): void => { if (!name.trim() && !Object.keys(changes).length) onCancel(); else setLeaving(false); };

  function commitGoal(goal: string): void {
    try { parseDailyGoalInput(goal); }
    catch (caught) { fail(errorText(caught, "Check the daily goal.")); return; }
    changeSetup({ goal: goal.trim() }); setGoalEdit(undefined); setMessage(undefined);
  }
  /** Up and Down in the lists of this screen; the settings lists have their own. */
  function move(direction: 1 | -1): void {
    const within = (index: number, last: number): number => Math.max(0, Math.min(last, index + direction));
    setMessage(undefined);
    if (step === LANGUAGE) setLanguageIndex(within(languageIndex, WORKBOOK_LANGUAGES.length - 1));
    else if (step === COPY) setCopyIndexes({ ...copyIndexes, [languageIndex]: within(copyIndex, sources.length) });
    else if (step === CREATE) setSummaryRow(within(summaryRow, CREATE_ROW));
  }
  function confirm(): void {
    if (step !== CREATE) open(step + 1);
    else if (summaryRow === CREATE_ROW) create();
    else if (summaryRow === GOAL_ROW) { setGoalEdit(setup.goal); setMessage(undefined); }
    else open(summaryRow);
  }
  function handleLeaveKey(key: Key): void {
    if (key.escape || (key.return && !leaving)) setLeaving(undefined);
    else if (key.return) onCancel();
    else if (key.upArrow || key.downArrow) setLeaving(key.downArrow);
  }

  const isSettingsList = step === MEANINGS || step === FIELDS || step === TAGS;
  useInput((input, key) => {
    if (key.ctrl && input === "c") onQuit();
    else if (leaving !== undefined) handleLeaveKey(key);
    else if (isSettingsList) return; // Its panel handles the keys.
    else if (goalEdit !== undefined) {
      handleEditKey(input, key, {
        commit: () => commitGoal(goalEdit), cancel: () => { setGoalEdit(undefined); setMessage(undefined); },
        clear: () => { setGoalEdit(""); setMessage(undefined); }, say: ({ text }) => setMessage({ text, color: "white" }),
      });
    } else if (key.escape) leave();
    else if (key.ctrl && input === "s") finish();
    else if (key.return) confirm();
    else if (key.upArrow || key.downArrow) move(key.upArrow ? -1 : 1);
    else if (key.ctrl && input === "u" && step === NAME) setName("");
    else if (key.leftArrow && step > NAME) open(step - 1);
    else if (key.rightArrow && step > NAME && step < CREATE) open(step + 1);
  });

  const layout = newWorkbookLayout(width, height);
  const { listWidth, previewWidth } = layout;
  const textWidth = Math.max(1, listWidth - MARKER_WIDTH);
  const previewRows = layout.rows - layout.noteRows + 1;
  const wayOut: KeyHint[] = [
    ...(step > NAME ? [["← back", "←"] as const] : []), ...(step > COPY && step < CREATE ? [["→ next", "→"] as const] : []),
    ...(step > NAME && step < CREATE ? [["Ctrl+S finish", "Ctrl+S"] as const] : []), ["Esc leave", "Esc"],
  ];
  const choose: KeyHint = ["↑↓ choose", "↑↓"];
  const stepName = SETUP_STEPS[step];
  const page = {
    layout, width, step: stepName, reached, skipped: sources.length ? null : "Copy" as const,
    question: step === CREATE ? `Create ${truncate(name.trim(), textWidth - 8)}?` : QUESTIONS[stepName][0], about: QUESTIONS[stepName][1],
    preview: <SetupPreview setup={setup} width={previewWidth} rows={previewRows} />,
  };
  function line(id: string, focused: boolean, [first, ...rest]: SettingCell[]): SettingLine {
    return { id, focused, element: <SettingRow focused={focused} width={listWidth} cells={[{ ...first, text: rowMarker(focused) + first.text }, ...rest]} /> };
  }
  /** A name and a gray note, which is cut before the name is. */
  function choice(id: string, focused: boolean, label: string, note: string): SettingLine {
    return line(id, focused, [{ text: padLine(label, Math.min(NAME_WIDTH - 1, textWidth)) }, { text: truncate(` ${note}`, textWidth - NAME_WIDTH + 1), color: AUXILIARY_TEXT_COLOR }]);
  }

  const leavePage = <SetupStepPage {...page} question="Leave without creating it?" preview={null}
    about={name.trim() ? `${truncate(name.trim(), textWidth - 31)} and its setup won't be saved.` : "Your changes won't be saved."}
    lines={["Continue", "Leave"].map((text, index) => line(text, Boolean(leaving) === (index === 1), [{ text }]))} note="" hints={[choose, "Enter confirm", "Esc continue"]} />;
  if (leaving !== undefined && !isSettingsList) return leavePage;

  if (isSettingsList) {
    const changed = setup !== initialSetup && JSON.stringify(partOf(setup, step)) !== JSON.stringify(partOf(initialSetup, step));
    const origin = source ? changed ? `Changed. ${source.name} stays as it is.` : `Copied from ${source.name}.` : changed ? "" : "Filled in for you.";
    const panel: SettingsPanel = {
      width: listWidth, height, maxRows: layout.rows, focused: leaving === undefined, dirty: false, onTop: () => {}, onBack: leave, save: finish, setNotice: () => {},
      step: {
        onPrevious: () => open(step - 1), onNext: () => open(step + 1), hints: wayOut,
        render: ({ lines, note, danger, hints }: SettingsStepList) => leaving !== undefined ? leavePage : <SetupStepPage {...page} lines={lines} hints={hints}
          note={note || truncate(origin, textWidth)} noteColor={danger ? DANGER_COLOR : note ? "white" : undefined} />,
      },
    };
    // No word has anything to lose yet.
    if (step === TAGS) return <TagSettings panel={panel} types={setup.tagTypes} wordsWithTags={() => 0} onChange={(tagTypes) => changeSetup({ tagTypes })} />;
    return <AttributeSettings key={stepName} panel={panel} part={step === MEANINGS ? "meanings" : "fields"} draft={setup.attributes} wordsWithField={() => 0} onChange={(attributes) => changeSetup({ attributes })} />;
  }

  if (step === NAME) {
    const isTaken = workbooks.some((workbook) => workbook.name.toLocaleLowerCase() === name.trim().toLocaleLowerCase());
    const note = message ?? (isTaken ? { text: "You already have a workbook with this name.", color: YELLOW_TIER_COLOR } : undefined);
    const input: SettingLine = { id: "name", focused: true, element: <SettingEditRow value={name} onChange={(value) => { setName(value); setMessage(undefined); }} inputWidth={textWidth} width={listWidth} inputKey="new-workbook-name" /> };
    return <SetupStepPage {...page} lines={[input]} note={note?.text ?? ""} noteColor={note?.color} hints={["Enter next", ...wayOut]} preview={workbooks.length ? <>
      <Text color={AUXILIARY_TEXT_COLOR}>Your workbooks</Text>
      {workbooks.slice(0, previewRows - 1).map((workbook) => <Text key={workbook.id} wrap="truncate-end">{padLine(workbook.name, NAME_WIDTH)}  <Text color={AUXILIARY_TEXT_COLOR}>{wordCount(workbook.wordCount)}</Text></Text>)}
    </> : null} />;
  }
  if (step === LANGUAGE) return <SetupStepPage {...page} note={message?.text ?? ""} noteColor={message?.color} hints={[choose, "Enter next", ...wayOut]}
    lines={WORKBOOK_LANGUAGES.map((candidate, index) => {
      const count = workbooks.filter((workbook) => hasLanguage(workbook, candidate)).length;
      return choice(candidate.name, index === languageIndex, candidate.name, count ? `${count} workbook${count === 1 ? "" : "s"} to copy` : "");
    })} />;
  if (step === COPY) return <SetupStepPage {...page} hints={[choose, "Enter next", ...wayOut]}
    note={source ? "Copies fields, tags and settings, but no words." : "Starts with the usual fields and tags."}
    lines={[
      ...sources.map((workbook, index) => choice(String(workbook.id), index === copyIndex, workbook.name, setupSummary(startingSetups[index]))),
      choice("none", !source, "Don't copy", `the usual setup${language.code ? ` for ${language.name}` : ""}`),
    ]} />;

  const valueWidth = Math.max(1, textWidth - LABEL_WIDTH);
  const values = [
    name.trim(), language.name, source?.name ?? (sources.length ? "Don't copy" : "Nothing to copy yet"), namesText(activeLabels(setup, "meaning"), valueWidth),
    namesText(activeLabels(setup, "optional"), valueWidth), tagsText(setup), setup.goal ? `${wordCount(Number(setup.goal))} per day` : "No goal",
  ];
  const summary = SUMMARY.map((label, index): SettingLine => index === GOAL_ROW && goalEdit !== undefined
    ? { id: label, focused: true, element: <SettingEditRow before={padLine(label, LABEL_WIDTH)} value={goalEdit} onChange={(value) => { setGoalEdit(value); setMessage(undefined); }} inputWidth={valueWidth} width={listWidth} inputKey="new-workbook-goal" /> }
    : line(label, index === summaryRow, [{ text: padLine(index === COPY ? "Copy setup" : label, LABEL_WIDTH) }, { text: truncate(values[index], valueWidth), color: index === COPY && !sources.length ? AUXILIARY_TEXT_COLOR : undefined }]));
  return <SetupStepPage {...page} note={message?.text ?? (goalEdit === undefined ? "" : "Words to practice each day. Leave empty for no goal.")} noteColor={message?.color}
    lines={[
      ...summary,
      { id: "rule", element: <Text color={TABLE_LINE_COLOR}>{" ".repeat(MARKER_WIDTH)}{"─".repeat(textWidth)}</Text> },
      line("create", summaryRow === CREATE_ROW, [{ text: "Create", color: ACCENT_COLOR }, { text: "   and open it, ready for /import or /add", color: AUXILIARY_TEXT_COLOR }]),
    ]}
    hints={goalEdit !== undefined ? panelHints({ focused: true, dirty: false }, [], true) : [choose, summaryRow === CREATE_ROW ? "Enter create" : "Enter change", ...wayOut]} />;
}

/** What one of the list pages changes. */
function partOf({ attributes, tagTypes }: WorkbookSetup, step: number): unknown {
  if (step === TAGS) return tagTypes;
  const meanings = attributes.fields.filter(({ role }) => role === "meaning");
  return step === MEANINGS ? meanings : [attributes.vocabularyLabel, attributes.fields.filter(({ role }) => role === "optional")];
}
