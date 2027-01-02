import { execFile, type ExecFileOptions } from "node:child_process";

type RunCommand = (command: string, args: string[], options: ExecFileOptions) => Promise<void>;

const runCommand: RunCommand = (command, args, options) => new Promise((resolve, reject) => {
  execFile(command, args, options, (error) => error ? reject(error) : resolve());
});

/** The system clipboard, on Windows only, like audio playback. */
export class Clipboard {
  private readonly platform: NodeJS.Platform;
  private readonly run: RunCommand;

  constructor(options: { platform?: NodeJS.Platform; run?: RunCommand } = {}) {
    this.platform = options.platform ?? process.platform;
    this.run = options.run ?? runCommand;
  }

  async write(text: string): Promise<void> {
    if (this.platform !== "win32") throw new Error("the clipboard is only available on Windows.");
    try {
      // An environment variable keeps every character as it is, while piped text would go through the console's code page.
      await this.run("powershell.exe", ["-NoProfile", "-NonInteractive", "-Command", "Set-Clipboard -Value $env:VOCABHELPER_COPY -ErrorAction Stop"], {
        env: { ...process.env, VOCABHELPER_COPY: text.replace(/\r?\n/g, "\r\n") }, windowsHide: true, timeout: 10_000,
      });
    } catch {
      throw new Error("Windows did not take the text. Try again.");
    }
  }
}
