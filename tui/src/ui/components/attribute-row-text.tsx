import { Text } from "ink";

export function AttributeRowText({ text, inactiveLabel }: { text: string; inactiveLabel?: string }): JSX.Element {
  if (inactiveLabel === undefined) return <>{text}</>;
  const labelEnd = Math.min(text.length, 2 + inactiveLabel.length);
  return <>{text.slice(0, 2)}<Text strikethrough dimColor>{text.slice(2, labelEnd)}</Text>{text.slice(labelEnd)}</>;
}
