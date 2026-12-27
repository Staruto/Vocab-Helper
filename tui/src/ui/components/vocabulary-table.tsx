import React from "react";
import { Text } from "ink";
import { isActiveAttribute } from "../../domain/attributes.js";
import { EntryRow, MetadataAttribute, TagType } from "../../data/db.js";
import { fitTagBadges, visibleAssignedTagGroups } from "../../domain/tag-display.js";
import { VOCABULARY_PAGE_SIZE } from "../../state/list-navigation.js";
import { padLine, displayWidth, truncate } from "../text-layout.js";
import { TAG_BADGE_COLOR } from "../theme.js";

export const PAGE_SIZE = VOCABULARY_PAGE_SIZE;

function buildEntryLabel(entry: EntryRow): string {
  return `#${entry.id} ${entry.vocabulary}`;
}

export function getPageCount(totalEntries: number): number {
  return Math.max(1, Math.ceil(totalEntries / PAGE_SIZE));
}

export function clampPageIndex(pageIndex: number, totalEntries: number): number {
  return Math.max(0, Math.min(pageIndex, getPageCount(totalEntries) - 1));
}

type VocabularyTableLayout = { border: string; header: string; columns: Array<Pick<MetadataAttribute, "key" | "label" | "role" | "displayOrder">>; widths: number[]; entries: EntryRow[] };

export function buildTableLayout(entries: EntryRow[], pageIndex: number, width: number, availableRows: number, vocabularyLabel: string, meaningLabel: string, attributes?: MetadataAttribute[]): VocabularyTableLayout {
  const totalWidth = Math.max(width, 40);
  const innerWidth = Math.max(20, totalWidth - 2);
  const columns = (attributes?.filter((a) => a.visible && isActiveAttribute(a)) ?? [
    { key: "vocab", label: vocabularyLabel, role: "vocabulary" as const, displayOrder: 0 },
    { key: "meaning_1", label: meaningLabel, role: "meaning" as const, displayOrder: 1 },
  ]).map((a) => ({ key: a.key, label: a.label, role: a.role, displayOrder: a.displayOrder }));
  const columnWidth = Math.max(12, Math.floor((innerWidth - columns.length + 1) / columns.length));
  const widths = columns.map((_c, i) => i === columns.length - 1 ? innerWidth - (columnWidth + 1) * (columns.length - 1) : columnWidth);
  const border = `+${widths.map((w) => "─".repeat(w)).join("+")}+`;
  const visibleRows = Math.max(1, Math.min(PAGE_SIZE, availableRows));
  const pageEntries = entries.slice(pageIndex * PAGE_SIZE, pageIndex * PAGE_SIZE + visibleRows);
  const header = `|${columns.map((c, i) => padLine(c.label, widths[i])).join("|")}|`;
  return { border, header, columns, widths, entries: pageEntries };
}

export function VocabularyTableCell({ entry, width, tagTypes, selected = false }: { entry: EntryRow; width: number; tagTypes: TagType[]; selected?: boolean }): JSX.Element {
  const tagNames = visibleAssignedTagGroups(entry, tagTypes).flatMap((group) => group.tagNames);
  const minimumVocabularyWidth = Math.min(width, 8);
  const badges = fitTagBadges(tagNames, Math.max(0, width - minimumVocabularyWidth - 1), displayWidth);
  if (badges.length === 0) return <>{padLine(buildEntryLabel(entry), width)}</>;
  const badgeWidth = badges.reduce((total, badge) => total + displayWidth(badge), 0) + badges.length - 1;
  const vocabularyWidth = Math.max(1, width - badgeWidth - 1);
  const vocabulary = truncate(buildEntryLabel(entry), vocabularyWidth);
  const gap = Math.max(1, width - displayWidth(vocabulary) - badgeWidth);
  return <><Text>{vocabulary}{" ".repeat(gap)}</Text>{badges.map((badge, index) => <React.Fragment key={`${index}-${badge}`}>{index > 0 ? " " : ""}<Text color={selected ? undefined : TAG_BADGE_COLOR}>{badge}</Text></React.Fragment>)}</>;
}
