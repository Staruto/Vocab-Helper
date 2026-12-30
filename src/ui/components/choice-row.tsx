import { Text } from "ink";
import { padLine } from "../text-layout.js";
import { SELECTED_ROW_COLOR, SELECTED_TEXT_COLOR } from "../theme.js";
import { AttributeRowText } from "./attribute-row-text.js";

type ChoiceRowProps = {
  text: string;
  selected: boolean;
  width: number;
  /** Text color while the row is not selected. */
  color?: string;
  /** The start of the text, crossed out because it is turned off. */
  inactiveLabel?: string;
};

/** One line of a list to choose from. The selected one has a marker, bold violet text, and a dark violet background. */
export function ChoiceRow({ text, selected, width, color, inactiveLabel }: ChoiceRowProps): JSX.Element {
  return <Text wrap="truncate-end" bold={selected} color={selected ? SELECTED_TEXT_COLOR : color} backgroundColor={selected ? SELECTED_ROW_COLOR : undefined}>
    <AttributeRowText text={padLine(`${selected ? ">" : " "} ${text}`, width)} inactiveLabel={inactiveLabel} />
  </Text>;
}
