import { render } from "ink";
import { TITLE } from "./ui/title.js";
import { backend } from "./ui/services.js";
import { enterAlternateScreen } from "./ui/terminal.js";
import { App } from "./ui/app.js";

function run(): void {
  const interactive = Boolean(process.stdin?.isTTY && process.stdout?.isTTY);
  if (!interactive) {
    console.log(TITLE);
    console.log("Open this app in an interactive terminal to use the TUI.");
    backend.close();
    return;
  }

  enterAlternateScreen();
  render(<App />, { exitOnCtrlC: false }); // Every page handles Ctrl+C itself, because a test asks first.
}

run();
