function writeToStdout(text: string): void {
  process.stdout?.write?.(text);
}

export function enterAlternateScreen(): void {
  writeToStdout("\x1b[?1049h\x1b[?25l\x1b[2J\x1b[H");
}

export function leaveAlternateScreen(): void {
  writeToStdout("\x1b[?1049l\x1b[?25h");
}
