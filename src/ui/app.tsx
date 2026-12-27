import { useEffect, useState } from "react";
import { useApp } from "ink";
import { CreateWorkbookInput, WorkbookConfigurationInput, WorkbookRow } from "../data/db.js";
import { SettingsScreen } from "./screens/settings/settings-screen.js";
import { type VocabularyListContext } from "../state/list-navigation.js";
import { localCalendarDay } from "../domain/calendar.js";
import { TtsRouter } from "../tts/tts.js";
import { createTtsProviderCatalog, createTtsVoicePreview, NULL_TTS_PROVIDER_ID, providerIdForEditor } from "../tts/tts-catalog.js";
import { backend, ttsEngineConfig, ttsStatus } from "./services.js";
import { leaveAlternateScreen } from "./terminal.js";
import { VocabularyScreen } from "./screens/vocabulary-screen.js";
import { PracticeProfileScreen } from "./screens/practice-profile-screen.js";
import { PracticeScreen } from "./screens/practice-screen.js";
import { MetadataSettingsScreen } from "./screens/settings/attribute-settings-screen.js";
import { TagSettingsScreen } from "./screens/settings/tag-settings-screen.js";
import { EntryViewScreen } from "./screens/entry-view-screen.js";
import { WorkbookWizard } from "./screens/workbook-wizard.js";
import { WorkbookDeleteConfirmScreen } from "./screens/workbook-delete-screen.js";
import { WorkbookMenuScreen } from "./screens/workbook-menu-screen.js";

type AppScreen =
  | { kind: "menu" }
  | { kind: "create-workbook" }
  | { kind: "edit-workbook"; workbook: WorkbookRow }
  | { kind: "delete-workbook"; workbook: WorkbookRow; confirm: string }
  | { kind: "settings"; workbook: WorkbookRow }
  | { kind: "tags"; workbook: WorkbookRow }
  | { kind: "add"; workbook: WorkbookRow }
  | { kind: "view"; workbook: WorkbookRow; entryId: number; editing?: boolean; listContext?: VocabularyListContext }
  | { kind: "profile"; workbook: WorkbookRow }
  | { kind: "practice"; workbook: WorkbookRow; count: number }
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
  const [workbooks, setWorkbooks] = useState<WorkbookRow[]>(() => backend.listWorkbooks());
  const [selectedIndex, setSelectedIndex] = useState(0);

  useEffect(() => {
    if (backend.getTtsSettings().enabled) ttsStatus.checkLocalEngines();
    const next = backend.listWorkbooks();
    setWorkbooks(next);
    const currentWorkbookId = backend.getCurrentWorkbookId();
    if (currentWorkbookId !== null) {
      const currentIndex = next.findIndex((workbook) => workbook.id === currentWorkbookId);
      setSelectedIndex(currentIndex >= 0 ? currentIndex : (next.length > 0 ? 0 : 0));
    } else {
      setSelectedIndex(next.length > 0 ? 0 : 0);
    }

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
    setScreen({ kind: "vocab", workbook });
  }

  function backToMenu(): void {
    const nextWorkbooks = backend.listWorkbooks();
    setWorkbooks(nextWorkbooks);
    const currentWorkbookId = backend.getCurrentWorkbookId();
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
    setScreen({ kind: "edit-workbook", workbook });
  }

  function handleCreateWorkbook(input: CreateWorkbookInput): void {
    const workbook = backend.createConfiguredWorkbook(input);
    backend.setCurrentWorkbookId(workbook.id);
    const nextWorkbooks = backend.listWorkbooks();
    setWorkbooks(nextWorkbooks);
    const nextIndex = nextWorkbooks.findIndex((item) => item.id === workbook.id);
    setSelectedIndex(nextIndex >= 0 ? nextIndex : (nextWorkbooks.length > 0 ? 0 : 0));
    setScreen({ kind: "menu" });
  }

  function handleUpdateWorkbook(workbookId: number, input: WorkbookConfigurationInput, confirmDataLoss: boolean): void {
    const updated = backend.updateConfiguredWorkbook(workbookId, input, confirmDataLoss);
    const nextWorkbooks = backend.listWorkbooks();
    setWorkbooks(nextWorkbooks);
    const nextIndex = nextWorkbooks.findIndex((item) => item.id === updated.id);
    setSelectedIndex(nextIndex >= 0 ? nextIndex : 0);
    setScreen({ kind: "menu" });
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

  if (screen.kind === "vocab") {
    return <VocabularyScreen workbook={screen.workbook} initialListContext={screen.listContext} onBackToMenu={backToMenu} onQuit={quit} onOpenSettings={() => setScreen({ kind: "settings", workbook: refreshWorkbook(screen.workbook.id) })} onOpenTags={() => setScreen({ kind: "tags", workbook: refreshWorkbook(screen.workbook.id) })} onOpenProfile={() => setScreen({ kind: "profile", workbook: refreshWorkbook(screen.workbook.id) })} onAddEntry={() => setScreen({ kind: "add", workbook: screen.workbook })} onViewEntry={(entryId, editing, listContext) => setScreen({ kind: "view", workbook: screen.workbook, entryId, editing, listContext })} onStartPractice={(count) => { const n = count ?? 15; setScreen({ kind: "practice", workbook: refreshWorkbook(screen.workbook.id), count: Math.min(n, backend.countEntries(screen.workbook.id)) }); }} />;
  }

  if (screen.kind === "profile") return <PracticeProfileScreen workbook={screen.workbook} onCancel={() => setScreen({ kind: "vocab", workbook: refreshWorkbook(screen.workbook.id) })} onQuit={quit} />;

  if (screen.kind === "practice") return <PracticeScreen workbook={screen.workbook} count={screen.count} tts={tts} onCancel={() => setScreen({ kind: "vocab", workbook: refreshWorkbook(screen.workbook.id) })} onQuit={quit} onDone={() => setScreen({ kind: "vocab", workbook: refreshWorkbook(screen.workbook.id) })} />;

  if (screen.kind === "settings") {
    const savedTtsSettings = backend.getTtsSettings();
    return <SettingsScreen workbook={screen.workbook} backend={backend} onCancel={() => setScreen({ kind: "vocab", workbook: refreshWorkbook(screen.workbook.id) })} onQuit={quit}
    ttsStatus={ttsStatus} savedTtsSettings={savedTtsSettings}
    onTtsSettingsSaved={({ enabled, providerId }) => {
      tts.setSelectedProviderId(enabled ? providerId : NULL_TTS_PROVIDER_ID);
      if (enabled && !savedTtsSettings.enabled) ttsStatus.checkLocalEngines();
    }}
    ttsEngineEditing={{
      store: ttsEngineConfig,
      onSaved: (engine) => {
        tts.stop();
        tts = createTtsRouter();
        void ttsStatus.recheck(providerIdForEditor(engine));
      },
      createPreview: (engine, draft) => createTtsVoicePreview(engine, draft, undefined, ttsStatus),
    }}
    renderAttributes={(panel, draft, leave) => <MetadataSettingsScreen panel={panel} draft={draft} onCancel={leave} />}
    renderTags={(panel, draft, leave) => <TagSettingsScreen workbook={screen.workbook} panel={panel} draft={draft} onSave={() => {}} onCancel={leave} onQuit={quit} />} />;
  }
  if (screen.kind === "tags") return <TagSettingsScreen workbook={screen.workbook} onSave={(draft, confirmDataLoss) => { backend.updateWorkbookTags(screen.workbook.id, draft, confirmDataLoss); setScreen({ kind: "vocab", workbook: refreshWorkbook(screen.workbook.id) }); }} onCancel={() => setScreen({ kind: "vocab", workbook: refreshWorkbook(screen.workbook.id) })} onQuit={quit} />;
  if (screen.kind === "view" || screen.kind === "add") return <EntryViewScreen key={screen.kind === "add" ? "new" : screen.entryId} workbook={screen.workbook} entryId={screen.kind === "add" ? null : screen.entryId} editing={screen.kind === "view" && screen.editing} tts={tts} onCreated={(entryId) => setScreen({ kind: "view", workbook: screen.workbook, entryId })} onNavigate={(entryId) => setScreen({ kind: "view", workbook: screen.workbook, entryId, editing: false, listContext: screen.kind === "view" ? screen.listContext : undefined })} onCancel={() => setScreen({ kind: "vocab", workbook: refreshWorkbook(screen.workbook.id), listContext: screen.kind === "view" ? screen.listContext : undefined })} onQuit={quit} />;

  if (screen.kind === "create-workbook") {
    return <WorkbookWizard onSave={(input) => handleCreateWorkbook(input)} onCancel={backToMenu} onQuit={quit} />;
  }

  if (screen.kind === "edit-workbook") {
    return (
      <WorkbookWizard
        existingWorkbook={screen.workbook}
        onSave={(input, confirmDataLoss) => handleUpdateWorkbook(screen.workbook.id, input, confirmDataLoss)}
        onCancel={backToMenu}
        onQuit={quit}
      />
    );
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
      onOpenWorkbook={openWorkbook}
      onCreateWorkbook={createWorkbook}
      onEditWorkbook={editWorkbook}
      onDeleteWorkbook={(workbook) => setScreen({ kind: "delete-workbook", workbook, confirm: "" })}
      onQuit={quit}
    />
  );
}
