import { Text } from "ink";
import { TABLE_LINE_COLOR } from "../theme.js";

/** Progress text whose bar shows the done part in color and the rest as a dim line. */
export function ProgressText({ text, color }: { text: string; color?: string }): JSX.Element {
  const [, done, rest, after] = text.match(/^([^─]*)(─*)(.*)$/)!;
  return <Text color={color}>{done}<Text color={TABLE_LINE_COLOR}>{rest}</Text>{after}</Text>;
}
