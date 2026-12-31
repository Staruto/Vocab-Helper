export const SETTINGS_SECTIONS = ["General", "Attributes", "Tags", "Import", "Test", "Appearance", "TTS"] as const;
export type SettingsSection = typeof SETTINGS_SECTIONS[number];

export function settingsTabLabel(index: number, changed: readonly boolean[] = []): string {
  return ` ${SETTINGS_SECTIONS[index]}${changed[index] ? "*" : ""} `;
}

/** Fit a contiguous window of whole tabs, separated by one space, around the selected one. */
export function settingsTabWindow(width: number, selected: number, changed: readonly boolean[] = []): number[] {
  const cost = (index: number) => settingsTabLabel(index, changed).length + 1;
  let first = selected;
  let last = selected;
  let used = cost(selected) - 1;
  while (first > 0 && used + cost(first - 1) <= width) used += cost(--first);
  while (last + 1 < SETTINGS_SECTIONS.length && used + cost(last + 1) <= width) used += cost(++last);
  return Array.from({ length: last - first + 1 }, (_, index) => first + index);
}
