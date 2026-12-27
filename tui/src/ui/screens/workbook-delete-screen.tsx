import { useEffect, useState } from "react";
import { Box, Text, useInput, useStdout } from "ink";
import { WorkbookRow } from "../../data/db.js";
import { CaretInputLine } from "../components/text-input.js";
import { centerLine, padLine } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR } from "../theme.js";

const WORKBOOK_DELETE_HINT = "Type yes to confirm. Enter deletes. Esc cancels.";

export function WorkbookDeleteConfirmScreen({
  workbook,
  onConfirm,
  onCancel,
  onQuit,
}: {
  workbook: WorkbookRow;
  onConfirm: () => void;
  onCancel: () => void;
  onQuit: () => void;
}): JSX.Element {
  const { stdout } = useStdout();
  const [width, setWidth] = useState(() => stdout?.columns ?? 80);
  const [confirm, setConfirm] = useState("");
  const [error, setError] = useState("");

  useEffect(() => {
    if (!stdout) {
      return;
    }

    const onResize = () => {
      setWidth(stdout.columns ?? 80);
    };

    stdout.on("resize", onResize);
    return () => {
      stdout.off("resize", onResize);
    };
  }, [stdout]);

  useInput((input, key) => {
    if (key.ctrl && input === "c") {
      onQuit();
      return;
    }

    if (key.escape) {
      onCancel();
      return;
    }

    if (key.return) {
      if (confirm.trim().toLowerCase() === "yes") {
        onConfirm();
        return;
      }
      setError("Type yes to delete.");
      return;
    }

  });

  return (
    <Box flexDirection="column">
      <Text color="cyan" bold>
        {centerLine("Delete workbook", width)}
      </Text>
      <Text color={AUXILIARY_TEXT_COLOR}>{padLine(`Workbook: ${workbook.name}`, width)}</Text>
      <Text>{padLine("", width)}</Text>
      <Text color={AUXILIARY_TEXT_COLOR}>{padLine(`Delete ${workbook.name}?`, width)}</Text>
      <Text>{padLine("", width)}</Text>
      <CaretInputLine prefix="> " value={confirm} onChange={(value) => { setConfirm(value); setError(""); }} width={width} color="cyan" inputKey="delete-workbook-confirm" />
      <Text>{padLine("", width)}</Text>
      <Text color={AUXILIARY_TEXT_COLOR}>{padLine(error || WORKBOOK_DELETE_HINT, width)}</Text>
    </Box>
  );
}
