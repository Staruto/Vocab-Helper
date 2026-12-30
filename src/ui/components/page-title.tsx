import React from "react";
import { Text } from "ink";
import { centerLine } from "../text-layout.js";
import { TITLE_COLOR } from "../theme.js";

/** The look of every title and section heading. Pages use `PageTitle`; this is for headings that start at the left edge. */
export function TitleText({ children }: { children: React.ReactNode }): JSX.Element {
  return <Text color={TITLE_COLOR} bold wrap="truncate-end">{children}</Text>;
}

/** A page's title, centered in `width` columns. */
export function PageTitle({ text, width }: { text: string; width: number }): JSX.Element {
  return <TitleText>{centerLine(text, width)}</TitleText>;
}
