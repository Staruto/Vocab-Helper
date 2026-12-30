import React from "react";
import { Text } from "ink";
import type { buildPracticeProfile } from "../display/profile-display.js";
import { padLine } from "../text-layout.js";
import { AUXILIARY_TEXT_COLOR } from "../theme.js";

/** Month labels above seven weekday rows, with one cell per practice day. */
export function PracticeCalendar({ profile, width }: { profile: ReturnType<typeof buildPracticeProfile>; width: number }): JSX.Element {
  return <>
    <Text color={AUXILIARY_TEXT_COLOR}>{padLine(profile.monthLabels, width)}</Text>
    {profile.rows.map((row) => <Text key={row.label}>
      <Text color={AUXILIARY_TEXT_COLOR}>{row.label}{" "}</Text>
      {row.cells.map((cell, index) => <React.Fragment key={cell.day}>{index > 0 ? " " : ""}<Text color={cell.color}>{cell.symbol}</Text></React.Fragment>)}
    </Text>)}
  </>;
}
