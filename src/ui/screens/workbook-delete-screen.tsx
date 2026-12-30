import { useState } from "react";
import { Box, Text, useInput } from "ink";
import type { WorkbookRow } from "../../data/db.js";
import { HintBar } from "../components/hint-bar.js";
import { PageTitle } from "../components/page-title.js";
import { CaretInputLine } from "../components/text-input.js";
import { padLine } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR, DANGER_COLOR, HIGHLIGHT_COLOR } from "../theme.js";
import { useTerminalSize } from "../use-terminal-size.js";

export function WorkbookDeleteConfirmScreen({ workbook, onConfirm, onCancel, onQuit }: { workbook: WorkbookRow; onConfirm: () => void; onCancel: () => void; onQuit: () => void }): JSX.Element {
  const { width } = useTerminalSize();
  const [confirm, setConfirm] = useState("");
  const [error, setError] = useState("");

  useInput((input, key) => {
    if (key.ctrl && input === "c") onQuit();
    else if (key.escape) onCancel();
    else if (key.return) {
      if (confirm.trim().toLowerCase() === "yes") onConfirm();
      else setError("Type yes to delete.");
    }
  });

  return <Box flexDirection="column">
    <PageTitle text="Delete workbook" width={width} />
    <Text color={AUXILIARY_TEXT_COLOR}>{padLine(`Workbook: ${workbook.name}`, width)}</Text>
    <Text>{padLine("", width)}</Text>
    <Text color={AUXILIARY_TEXT_COLOR}>{padLine("Delete this workbook and its words? Type yes to confirm.", width)}</Text>
    <Text>{padLine("", width)}</Text>
    <CaretInputLine prefix="> " value={confirm} onChange={(value) => { setConfirm(value); setError(""); }} width={width} color={HIGHLIGHT_COLOR} inputKey="delete-workbook-confirm" />
    <Text color={DANGER_COLOR}>{padLine(error, width)}</Text>
    <HintBar hints={["Enter delete", "Esc cancel"]} width={width} />
  </Box>;
}
