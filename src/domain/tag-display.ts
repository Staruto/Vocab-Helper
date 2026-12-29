import { EntryRow, TagType } from "../data/db.js";

export type VisibleTagGroup = { typeId: number; typeName: string; tagNames: string[] };

export function visibleAssignedTagGroups(entry: Pick<EntryRow, "tags">, tagTypes: TagType[]): VisibleTagGroup[] {
  const assignedIds = new Set(entry.tags.map((tag) => tag.id));
  return tagTypes.flatMap((type) => {
    if (!type.visible) return [];
    const tagNames = type.tags.filter((tag) => assignedIds.has(tag.id)).map((tag) => tag.name);
    return tagNames.length ? [{ typeId: type.id, typeName: type.name, tagNames }] : [];
  });
}

export function fitTagBadges(tagNames: string[], maxWidth: number, measure: (text: string) => number, format = (name: string) => `[${name}]`, gap = 1): string[] {
  const badges: string[] = [];
  let used = 0;
  for (const name of tagNames) {
    const badge = format(name);
    const nextWidth = measure(badge) + (badges.length ? gap : 0);
    if (used + nextWidth > maxWidth) continue;
    badges.push(badge);
    used += nextWidth;
  }
  return badges;
}
