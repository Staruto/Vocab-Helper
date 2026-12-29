import { padLine } from "./text-layout.js";

type CommandSpec = {
  name: string;
  hint: string;
};

export type ParameterizedCommand = "edit" | "delete";
export const COMMAND_SUGGESTION_ROWS = 6;
const COMMANDS: CommandSpec[] = [
  { name: "list", hint: "Order and refresh entries" },
  { name: "search", hint: "Search visible vocabulary properties" },
  { name: "add", hint: "Add a new entry" },
  { name: "import", hint: "Import from a file or pasted text; add a path or paste" },
  { name: "edit", hint: "Open entry details in edit mode" },
  { name: "delete", hint: "Delete an entry by id" },
  { name: "menu", hint: "Return to the workbook menu" },
  { name: "help", hint: "Show command help" },
  { name: "setting", hint: "Configure workbook fields" },
  { name: "tag", hint: "Manage workbook tags" },
  { name: "view", hint: "View entry details and status" },
  { name: "profile", hint: "Show practice calendar and streaks" },
  { name: "test", hint: "Practice vocabulary (15 questions)" },
  { name: "exit", hint: "Exit the app" },
];

export function normalizeCommand(input: string): string[] {
  const cleaned = input.trim().replace(/^\/+/, "");
  if (!cleaned) {
    return [];
  }
  return cleaned.split(/\s+/);
}

export function buildHelpLines(): string[] {
  return [
    "Commands:",
    ...COMMANDS.map((command) => `  ${`/${command.name}`.padEnd(10)}${command.hint}`),
    "/edit <id> opens detail editing; Ctrl+E edits while viewing.",
    "↑/↓ navigates rows, search, and command; Enter opens the selected entry.",
    "On a selected row, / starts a command, Ctrl+T toggles ★, and Ctrl+R toggles △.",
    "←/→ changes pages.",
    "Esc clears a command or search, cancels a form, or opens the menu.",
  ];
}

export function getCommandPrefix(buffer: string): string | null {
  if (!buffer.startsWith("/")) {
    return null;
  }

  const afterSlash = buffer.slice(1);
  if (afterSlash.includes(" ")) {
    return null;
  }

  return afterSlash.toLowerCase();
}

export function buildCommandSuggestions(buffer: string): CommandSpec[] {
  const prefix = getCommandPrefix(buffer);
  if (prefix === null) {
    return [];
  }

  if (prefix === "") {
    return COMMANDS;
  }

  return COMMANDS.filter((command) => command.name.startsWith(prefix));
}

function buildSuggestionLine(command: CommandSpec, width: number): { commandText: string; hintText: string } {
  const totalWidth = Math.max(width, 40);
  const leftWidth = Math.max(12, Math.min(16, Math.floor(totalWidth * 0.22)));
  const rightWidth = Math.max(1, totalWidth - 3 - leftWidth);
  return {
    commandText: padLine(`/${command.name}`, leftWidth),
    hintText: padLine(command.hint, rightWidth),
  };
}

export function buildSuggestionLines(suggestions: CommandSpec[], selectedIndex: number, width: number, scrollOffset = 0, rowCount = COMMAND_SUGGESTION_ROWS): Array<{ commandText: string; hintText: string }> {
  if (suggestions.length === 0) {
    return [
      { commandText: padLine("No matching commands.", width - 1), hintText: "" },
      ...Array.from({ length: rowCount - 1 }, () => ({ commandText: "", hintText: "" })),
    ];
  }

  const rows = suggestions.slice(scrollOffset, scrollOffset + rowCount).map((command) =>
    buildSuggestionLine(command, width),
  );
  while (rows.length < rowCount) {
    rows.push({ commandText: "", hintText: "" });
  }
  return rows;
}
