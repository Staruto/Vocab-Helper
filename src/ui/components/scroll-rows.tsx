import React, { useState } from "react";
import { Text, useInput } from "ink";
import { padLine } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR } from "../theme.js";
import { moreIndicator } from "../viewport.js";
import { HINT_SEPARATOR } from "./hint-bar.js";

/** Shows one-row items, scrolling with Up/Down when they do not fit in maxRows. */
export function ScrollRows({ rows, maxRows, width, active = true }: { rows: Array<{ id: string; element: JSX.Element }>; maxRows: number; width: number; active?: boolean }): JSX.Element {
  const [offset, setOffset] = useState(0);
  const overflows = rows.length > maxRows;
  const viewport = overflows ? Math.max(1, maxRows - 1) : rows.length;
  const lastOffset = Math.max(0, rows.length - viewport);
  const first = Math.min(offset, lastOffset);
  useInput((_input, key) => {
    if (key.upArrow) setOffset(Math.max(0, first - 1));
    else if (key.downArrow) setOffset(Math.min(lastOffset, first + 1));
  }, { isActive: active && overflows });
  return <>
    {rows.slice(first, first + viewport).map(({ id, element }) => <React.Fragment key={id}>{element}</React.Fragment>)}
    {overflows ? <Text color={AUXILIARY_TEXT_COLOR}>{padLine(`↑↓ scroll${HINT_SEPARATOR}${moreIndicator(first, viewport, rows.length).trim()}`, width)}</Text> : null}
  </>;
}
