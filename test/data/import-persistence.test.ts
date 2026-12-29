import assert from "node:assert/strict";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { VocabularyRepository } from "../../src/data/db.js";
import { createOrchestrationController } from "../../src/state/ink-orchestration.js";
import { createOrchestrationCapabilities } from "../../src/state/orchestration-runner.js";
import { createInitialState, type OrchestrationCapabilities } from "../../src/state/orchestration.js";

async function withImport(
  run: (context: { repository: VocabularyRepository; workbookId: number; path: string; record: (word: string, meaning: string) => string; write: (...records: string[]) => void; open: (overrides?: (capabilities: OrchestrationCapabilities) => OrchestrationCapabilities) => ReturnType<typeof createOrchestrationController> }) => Promise<void>,
): Promise<void> {
  const directory = mkdtempSync(join(tmpdir(), "vocabhelper-import-"));
  const path = join(directory, "words.txt");
  const repository = new VocabularyRepository(":memory:");
  try {
    const workbook = repository.createWorkbook("Import");
    await run({
      repository, workbookId: workbook.id, path,
      record: (word, meaning) => `${workbook.vocabularyLabel}: ${word}\n${workbook.meaningAttributes[0].label}: ${meaning}`,
      write: (...records) => writeFileSync(path, records.join("\n\n")),
      open: (overrides = (capabilities) => capabilities) => createOrchestrationController(createInitialState(repository.getWorkbook(workbook.id)!, repository.listEntries(workbook.id)), overrides(createOrchestrationCapabilities(repository)), () => {}),
    });
  } finally { repository.close(); rmSync(directory, { recursive: true, force: true }); }
}

for (const preserve of [true, false]) {
  test(`an import that ${preserve ? "keeps" : "resets"} test data applies the choice to every changed word`, () => withImport(async ({ repository, workbookId, path, record, write, open }) => {
    const [first, second, unchanged] = ["first", "second", "unchanged"].map((word) => repository.addEntry(workbookId, word, "old"));
    repository.completePracticeSession(workbookId, [first, second, unchanged].map(({ id }) => ({ entryId: id, answers: [false, true] })), "2026-10-25");
    const before = repository.listEntries(workbookId);
    const history = repository.listDailyPractice(workbookId);
    write(record("first", "new"), record("second", "new"), record("unchanged", "old"), record("added", "new"), "bad line");
    const controller = open();
    await controller.dispatch({ type: "importPathLoadRequested", path: `"${path}"` });
    assert.ok(controller.getState().mode.kind === "importPreview");
    if (!preserve) await controller.dispatch({ type: "importTestDataToggled" });
    await controller.dispatch({ type: "importRememberToggled" });
    assert.deepEqual(repository.listEntries(workbookId), before);
    await controller.dispatch({ type: "importConfirmed" });
    const state = controller.getState();
    assert.equal(state.mode.kind, "command");
    const lines = state.message!.text.split("\n");
    assert.equal(lines[0], "Added 1, updated 2, unchanged 1, skipped 1.");
    assert.match(lines[1], /opens this file first/);
    assert.equal(state.entries.length, 4);
    assert.equal(state.workbook.importFilePath, path);
    assert.equal(repository.getWorkbook(workbookId)!.importFilePath, path);
    for (const { id } of [first, second]) {
      assert.equal(repository.getEntry(id)!.meaning, "new");
      assert.deepEqual(repository.getEntryStats(id), preserve ? repository.getEntryStats(unchanged.id) : {
        testCount: 0, errorCount: 0, lastTested: null, nextTestDeadline: null, tier: "gray",
      });
    }
    assert.deepEqual(repository.getEntry(unchanged.id), before[2]);
    assert.deepEqual(repository.listDailyPractice(workbookId), history);
  }));
}

test("records left out are not written, and cancelling writes nothing", () => withImport(async ({ repository, workbookId, path, record, write, open }) => {
  const kept = repository.addEntry(workbookId, "kept", "old");
  write(record("kept", "new"), record("added", "new"));
  const controller = open();
  await controller.dispatch({ type: "importPathLoadRequested", path });
  await controller.dispatch({ type: "importRecordToggled" });
  await controller.dispatch({ type: "modeCancelled" });
  assert.equal(repository.countEntries(workbookId), 1);
  await controller.dispatch({ type: "importPathLoadRequested", path });
  await controller.dispatch({ type: "importRecordToggled" });
  await controller.dispatch({ type: "importConfirmed" });
  assert.equal(controller.getState().message?.text, "Added 1, updated 0, unchanged 0, left out 1.");
  assert.deepEqual(repository.getEntry(kept.id), kept);
  assert.equal(repository.getWorkbook(workbookId)!.importFilePath, null);
}));

test("a reload compares against current entries, and a failed path save still reports the import", () => withImport(async ({ repository, workbookId, path, record, write, open }) => {
  write(record("word", "meaning"));
  const controller = open((capabilities) => ({ ...capabilities, import: { ...capabilities.import, saveWorkbookImportPath() { throw new Error("Disk full"); } } }));
  await controller.dispatch({ type: "importPathLoadRequested", path });
  const statuses = () => { const { mode } = controller.getState(); assert.ok(mode.kind === "importPreview"); return mode.rows.map((row) => row.status); };
  assert.deepEqual(statuses(), ["new"]);
  const entry = repository.addEntry(workbookId, "word", "meaning");
  write(record("word", "meaning"), record("later", "x"));
  await controller.dispatch({ type: "importReloadRequested" });
  assert.deepEqual(statuses(), ["unchanged", "new"]);
  await controller.dispatch({ type: "importRememberToggled" });
  await controller.dispatch({ type: "importConfirmed" });
  assert.deepEqual(controller.getState().message!.text.split("\n"), ["Added 1, updated 0, unchanged 1.", "Could not remember the file: Disk full"]);
  assert.deepEqual(repository.getEntry(entry.id), entry);
}));
