/**
 * Runs the tests, or only a part of them:
 *   tsx test/run.ts               every test
 *   tsx test/run.ts quick         everything except the slow page tests in screens/
 *   tsx test/run.ts screen star   only the page tests whose path contains "star"
 */
import { spawnSync } from "node:child_process";
import { readdirSync } from "node:fs";
import { availableParallelism } from "node:os";
import { fileURLToPath } from "node:url";

/** Ends a test that hangs. The slowest page test needs about 15 seconds. */
const TIME_LIMIT_MS = 90_000;

const [mode = "all", ...names] = process.argv.slice(2);
const root = fileURLToPath(new URL("..", import.meta.url));
const files = readdirSync(new URL(".", import.meta.url), { recursive: true, encoding: "utf8" })
  .map((file) => file.replaceAll("\\", "/"))
  .filter((file) => file.endsWith(".test.ts"))
  .sort();
const screens = files.filter((file) => file.startsWith("screens/"));

function fail(message: string): never {
  console.error(message);
  process.exit(1);
}

function select(): string[] {
  if (mode === "all") return files;
  if (mode === "quick") return files.filter((file) => !screens.includes(file));
  if (mode !== "screen") return fail(`Unknown part "${mode}". Use quick, screen, or nothing for every test.`);
  const pages = `Page tests:\n${screens.map((file) => `  ${file.slice("screens/".length, -".test.ts".length)}`).join("\n")}`;
  if (names.length === 0) return fail(`Name a page, for example: npm run test:screen -- star\n${pages}`);
  const unknown = names.filter((name) => !screens.some((file) => file.slice("screens/".length).includes(name)));
  if (unknown.length > 0) return fail(`No page test matches "${unknown.join('", "')}".\n${pages}`);
  return screens.filter((file) => names.some((name) => file.slice("screens/".length).includes(name)));
}

// Page tests mostly wait for the app to draw, so more of them can run at once than there are processor cores.
const concurrency = Math.max(2, Math.ceil(availableParallelism() * 1.5));
const result = spawnSync(process.execPath, [
  "--import", "tsx", "--test", `--test-concurrency=${concurrency}`, `--test-timeout=${TIME_LIMIT_MS}`, "--test-force-exit",
  ...select().map((file) => `test/${file}`),
], { cwd: root, stdio: "inherit", env: { ...process.env, VOCAB_HELPER_PICTURES: "off" } }); // The simulated terminals do not answer what they can show.
if (result.error) fail(result.error.message);
process.exit(result.status ?? 1);
