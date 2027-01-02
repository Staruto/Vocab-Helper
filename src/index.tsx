import { render } from "ink";
import { TITLE } from "./ui/title.js";
import { backend } from "./ui/services.js";
import { enterAlternateScreen } from "./ui/terminal.js";
import { App } from "./ui/app.js";
import { startPictures } from "./ui/pictures/pictures.js";

async function run(): Promise<void> {
  const interactive = Boolean(process.stdin?.isTTY && process.stdout?.isTTY);
  if (!interactive) {
    console.log(TITLE);
    console.log("Open this app in an interactive terminal to use the TUI.");
    backend.close();
    return;
  }

  const stdout = await startPictures();
  enterAlternateScreen();
  render(<App />, { stdout, exitOnCtrlC: false }); // Every page handles Ctrl+C itself, because a test asks first.
}

await run();
