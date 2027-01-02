import { useEffect, useRef, useState } from "react";
import { useApp } from "ink";
import { CreateWorkbookInput, NewWorkbookSettings, WorkbookRow, WorkbookSummary } from "../data/db.js";
import { SettingsScreen } from "./screens/settings/settings-screen.js";
import { type VocabularyListContext } from "../state/list-navigation.js";
import { localCalendarDay } from "../domain/calendar.js";
import type { Question, TestSettings } from "../domain/questions.js";
import { TtsRouter } from "../tts/tts.js";
import { createTtsProviderCatalog, createTtsVoicePreview, NULL_TTS_PROVIDER_ID, providerIdForEditor } from "../tts/tts-catalog.js";
import { backend, pictureTrialCapabilities, ttsEngineConfig, ttsStatus } from "./services.js";
import { leaveAlternateScreen } from "./terminal.js";
import { VocabularyScreen } from "./screens/vocabulary-screen.js";
import { PracticeProfileScreen } from "./screens/practice-profile-screen.js";
import { PracticeScreen } from "./screens/practice-screen.js";
import { askableTypes, PracticeStartScreen } from "./screens/practice-start-screen.js";
import type { SettingsSection } from "./screens/settings/settings-navigation.js";
import { EntryViewScreen } from "./screens/entry-view-screen.js";
import { NewWorkbookScreen } from "./screens/new-workbook-screen.js";
import { WorkbookDeleteConfirmScreen } from "./screens/workbook-delete-screen.js";
import { WorkbookMenuScreen } from "./screens/workbook-menu-screen.js";

type TrailStop = { workbook: WorkbookRow; entryId: number };
type AppScreen =
  | { kind: "menu" }
  | { kind: "create-workbook" }
  | { kind: "delete-workbook"; workbook: WorkbookRow; confirm: string }
  | { kind: "settings"; workbook: WorkbookRow; section?: SettingsSection; fromMenu?: boolean }
  | { kind: "add"; workbook: WorkbookRow }
  | { kind: "view"; workbook: WorkbookRow; entryId: number; editing?: boolean; listContext?: VocabularyListContext; /** The workbook whose list is open. The entry can be from another one. */ home: WorkbookRow; /** The entries whose links led here, the first one opened from the list. */ trail?: TrailStop[] }
  | { kind: "profile"; workbook: WorkbookRow }
  | { kind: "practice-start"; workbook: WorkbookRow }
  | { kind: "practice"; workbook: WorkbookRow; settings: TestSettings; questions?: Question[]; /** A test of the words with a picture, which is not saved. */ trial?: boolean }
  | { kind: "vocab"; workbook: WorkbookRow; listContext?: VocabularyListContext };
function createTtsRouter(): TtsRouter {
  const { enabled, providerId } = backend.getTtsSettings();
  return new TtsRouter(createTtsProviderCatalog(ttsEngineConfig.preferences), enabled ? providerId : NULL_TTS_PROVIDER_ID, {
    getEngineStatus: (id) => ttsStatus.read(id)?.status,
    observeSynthesis: (id) => ttsStatus.observeSynthesis(id),
    playbackUnavailable: ttsStatus.playbackNotice,
  });
}
let tts = createTtsRouter();

export function App(): JSX.Element {
  const { exit } = useApp();
  const [screen, setScreen] = useState<AppScreen>(() => ({ kind: "menu" }));
  const [workbooks, setWorkbooks] = useState<WorkbookSummary[]>(() => backend.listWorkbooks());
  // Known from the first frame on, so an early Enter opens the workbook that was used last.
  const [selectedIndex, setSelectedIndex] = useState(() => Math.max(0, workbooks.findIndex((workbook) => workbook.id === backend.getCurrentWorkbookId())));
  const [previewOpen, setPreviewOpen] = useState(false);
  // Pasted import text outlives the vocabulary screen, but not the open workbook.
  const importDraft = useRef("");

  useEffect(() => {
    if (backend.getTtsSettings().enabled) ttsStatus.checkLocalEngines();
    return () => {
      ttsStatus.stop();
      tts.stop();
      leaveAlternateScreen();
      backend.close();
    };
  }, []);

  useEffect(() => {
    if (screen.kind !== "menu" && screen.kind !== "vocab") return;
    let displayedDay = localCalendarDay();
    const timer = setInterval(() => {
      const today = localCalendarDay();
      if (today !== displayedDay) {
        setWorkbooks(backend.listWorkbooks());
        setScreen((current) => {
          if (current.kind !== "vocab") return current;
          const workbook = backend.getWorkbook(current.workbook.id);
          return workbook ? { ...current, workbook } : current;
        });
        displayedDay = today;
      }
    }, 30_000);
    return () => clearInterval(timer);
  }, [screen.kind]);

  function openWorkbook(workbook: WorkbookRow): void {
    backend.setCurrentWorkbookId(workbook.id);
    importDraft.current = "";
    setScreen({ kind: "vocab", workbook });
  }

  function backToMenu(selectedWorkbookId?: number): void {
    const nextWorkbooks = backend.listWorkbooks();
    setWorkbooks(nextWorkbooks);
    const currentWorkbookId = selectedWorkbookId ?? backend.getCurrentWorkbookId();
    if (currentWorkbookId !== null) {
      const currentIndex = nextWorkbooks.findIndex((workbook) => workbook.id === currentWorkbookId);
      setSelectedIndex(currentIndex >= 0 ? currentIndex : (nextWorkbooks.length > 0 ? 0 : 0));
    } else {
      setSelectedIndex(nextWorkbooks.length > 0 ? 0 : 0);
    }
    setScreen({ kind: "menu" });
  }

  function createWorkbook(): void {
    setScreen({ kind: "create-workbook" });
  }

  function editWorkbook(workbook: WorkbookRow): void {
    setScreen({ kind: "settings", workbook, section: "General", fromMenu: true });
  }

  function handleCreateWorkbook(input: CreateWorkbookInput, settings: NewWorkbookSettings): void {
    openWorkbook(backend.createConfiguredWorkbook(input, settings));
  }

  function handleDeleteWorkbook(workbook: WorkbookRow): void {
    const nextCurrentId = backend.deleteWorkbook(workbook.id);
    const nextWorkbooks = backend.listWorkbooks();
    setWorkbooks(nextWorkbooks);
    if (nextCurrentId === null) {
      setSelectedIndex(nextWorkbooks.length > 0 ? 0 : 0);
    } else {
      const nextIndex = nextWorkbooks.findIndex((item) => item.id === nextCurrentId);
      setSelectedIndex(nextIndex >= 0 ? nextIndex : (nextWorkbooks.length > 0 ? 0 : 0));
    }
    setScreen({ kind: "menu" });
  }

  function quit(): void {
    leaveAlternateScreen();
    backend.close();
    exit();
  }

  function refreshWorkbook(workbookId: number): WorkbookRow {
    return backend.getWorkbook(workbookId) ?? workbooks.find((w) => w.id === workbookId)!;
  }

  /** Without a number of words, the settings come first, unless there are no words to ask. */
  function startPractice(workbook: WorkbookRow, count?: number | "pictures"): void {
    if (count === "pictures") return setScreen({ kind: "practice", workbook: { ...workbook, name: `${workbook.name} (pictures, not saved)` }, settings: workbook.testSettings, trial: true });
    if (count === undefined && workbook.wordCount) setScreen({ kind: "practice-start", workbook });
    else setScreen({ kind: "practice", workbook, settings: { mode: workbook.testSettings.mode, types: askableTypes(workbook, tts), words: count ?? workbook.testSettings.words } });
  }

  if (screen.kind === "vocab") {
    return <VocabularyScreen workbook={screen.workbook} importDraft={importDraft} initialListContext={screen.listContext} onBackToMenu={backToMenu} onQuit={quit} onOpenSettings={() => setScreen({ kind: "settings", workbook: refreshWorkbook(screen.workbook.id) })} onOpenTags={() => setScreen({ kind: "settings", workbook: refreshWorkbook(screen.workbook.id), section: "Tags" })} onOpenProfile={() => setScreen({ kind: "profile", workbook: refreshWorkbook(screen.workbook.id) })} onAddEntry={() => setScreen({ kind: "add", workbook: screen.workbook })} onViewEntry={({ id, workbookId }, editing, listContext) => setScreen({ kind: "view", workbook: refreshWorkbook(workbookId), entryId: id, editing, listContext, home: screen.workbook })} onStartPractice={(count) => startPractice(refreshWorkbook(screen.workbook.id), count)} />;
  }

  if (screen.kind === "profile") return <PracticeProfileScreen workbook={screen.workbook} onCancel={() => setScreen({ kind: "vocab", workbook: refreshWorkbook(screen.workbook.id) })} onQuit={quit} />;

  if (screen.kind === "practice-start") return <PracticeStartScreen workbook={screen.workbook} tts={tts} onStart={(settings, questions) => setScreen({ kind: "practice", workbook: screen.workbook, settings, questions })} onCancel={() => setScreen({ kind: "vocab", workbook: refreshWorkbook(screen.workbook.id) })} onQuit={quit} />;

  if (screen.kind === "practice") return <PracticeScreen workbook={screen.workbook} settings={screen.settings} questions={screen.questions} tts={tts} capabilities={screen.trial ? pictureTrialCapabilities : undefined} onCancel={() => setScreen({ kind: "vocab", workbook: refreshWorkbook(screen.workbook.id) })} onQuit={quit} />;

  if (screen.kind === "settings") {
    return <SettingsScreen workbook={screen.workbook} backend={backend} initialSection={screen.section} onCancel={() => screen.fromMenu ? backToMenu(screen.workbook.id) : setScreen({ kind: "vocab", workbook: refreshWorkbook(screen.workbook.id) })} onQuit={quit}
    ttsStatus={ttsStatus} savedTtsSettings={backend.getTtsSettings()}
    ttsEngines={{ store: ttsEngineConfig, createPreview: (engine, preferences) => createTtsVoicePreview(engine, preferences, undefined, ttsStatus) }}
    onTtsSettingsSaved={({ enabled }, previous, engines) => {
      tts.stop();
      tts = createTtsRouter();
      if (!enabled) return;
      for (const engine of engines) void ttsStatus.recheck(providerIdForEditor(engine));
      if (!previous.enabled) ttsStatus.checkLocalEngines();
    }} />;
  }
  if (screen.kind === "add") {
    return <EntryViewScreen key="new" workbook={screen.workbook} entryId={null} tts={tts} onCreated={(entryId) => setScreen({ kind: "view", workbook: screen.workbook, entryId, home: screen.workbook })}
      onNavigate={() => {}} onOpenLink={() => {}} onCancel={() => setScreen({ kind: "vocab", workbook: refreshWorkbook(screen.workbook.id) })} onQuit={quit} />;
  }

  if (screen.kind === "view") {
    const { workbook, entryId, listContext, home, trail = [] } = screen;
    const previous = trail.at(-1);
    return <EntryViewScreen key={entryId} workbook={workbook} entryId={entryId} editing={screen.editing} tts={tts}
      openedFrom={previous ? backend.getEntry(previous.entryId)?.vocabulary : null} otherWorkbook={home.id !== workbook.id}
      onCreated={() => {}}
      onNavigate={(nextId) => setScreen({ kind: "view", workbook, entryId: nextId, listContext, home, trail })}
      onOpenLink={(target) => {
        // Going to an entry that is already on the trail goes back to it, so two linked words do not pile up.
        const visited = trail.findIndex((stop) => stop.entryId === target.id);
        const nextTrail = visited >= 0 ? trail.slice(0, visited) : [...trail, { workbook, entryId }];
        setScreen({ kind: "view", workbook: refreshWorkbook(target.workbookId), entryId: target.id, listContext, home, trail: nextTrail });
      }}
      onCancel={() => setScreen(previous ? { kind: "view", ...previous, listContext, home, trail: trail.slice(0, -1) } : { kind: "vocab", workbook: refreshWorkbook(home.id), listContext })} onQuit={quit} />;
  }

  if (screen.kind === "create-workbook") {
    return <NewWorkbookScreen onCreate={handleCreateWorkbook} onCancel={backToMenu} onQuit={quit} />;
  }

  if (screen.kind === "delete-workbook") {
    return (
      <WorkbookDeleteConfirmScreen
        workbook={screen.workbook}
        onConfirm={() => handleDeleteWorkbook(screen.workbook)}
        onCancel={backToMenu}
        onQuit={quit}
      />
    );
  }

  return (
    <WorkbookMenuScreen
      workbooks={workbooks}
      selectedIndex={selectedIndex}
      onSelectedIndexChange={setSelectedIndex}
      previewOpen={previewOpen}
      onPreviewOpenChange={setPreviewOpen}
      onOpenWorkbook={openWorkbook}
      onCreateWorkbook={createWorkbook}
      onEditWorkbook={editWorkbook}
      onDeleteWorkbook={(workbook) => setScreen({ kind: "delete-workbook", workbook, confirm: "" })}
      onQuit={quit}
    />
  );
}
