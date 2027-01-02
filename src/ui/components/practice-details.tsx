import { Box, Text } from "ink";
import type { EntryRow, TagType, WorkbookRow } from "../../data/db.js";
import { padLine } from "../text-layout.js";
import { ERROR_COLOR, SUCCESS_COLOR } from "../theme.js";
import { useEntryPage } from "../use-entry-page.js";
import { useTerminalSize } from "../use-terminal-size.js";
import { usableRows } from "../viewport.js";
import { pictureFor } from "../pictures/pictures.js";
import { detailPicture, EntryDetails } from "./entry-details.js";
import { HintBar, type KeyHint } from "./hint-bar.js";

/** The full details of a word in a test. Its linked words are only shown, because opening them would leave the test. */
export function PracticeDetails({ workbook, entry, tagTypes, message = "", audioMessage, hints }: {
  workbook: WorkbookRow; entry: EntryRow; tagTypes: TagType[]; message?: string; audioMessage: string; hints: readonly KeyHint[];
}): JSX.Element | null {
  const { width, height } = useTerminalSize();
  const picture = detailPicture(pictureFor(workbook, entry), width, height);
  const page = useEntryPage(workbook, entry, tagTypes, picture?.pageWidth ?? width);
  if (!page) return null;
  return <Box flexDirection="column">
    <EntryDetails title={{ vocabulary: entry.vocabulary }} page={page} picture={picture} width={width} maxRows={usableRows(height) - 1 - (message ? 1 : 0) - (audioMessage ? 1 : 0)} />
    {message ? <Text color={SUCCESS_COLOR}>{padLine(message, width)}</Text> : null}
    {audioMessage ? <Text color={ERROR_COLOR}>{padLine(audioMessage, width)}</Text> : null}
    <HintBar hints={hints} width={width} />
  </Box>;
}
