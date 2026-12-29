export const LIST_ORDER_OPTIONS = [
  { value: "add_asc", label: "Added: oldest first", parameter: "add asc", summary: "oldest first" },
  { value: "add_desc", label: "Added: newest first", parameter: "add desc", summary: "newest first" },
  { value: "error_asc", label: "Error count: ascending", parameter: "error asc", summary: "fewest errors first" },
  { value: "error_desc", label: "Error count: descending", parameter: "error desc", summary: "most errors first" },
] as const;

export type ListOrder = typeof LIST_ORDER_OPTIONS[number]["value"];
export const LIST_ORDER_USAGE = "Usage: /list [add asc | add desc | error asc | error desc]";

export function parseListOrder(args: string[]): ListOrder | null {
  if (args.length !== 2) return null;
  return LIST_ORDER_OPTIONS.find((option) => option.parameter === args.join(" ").toLowerCase())?.value ?? null;
}

export function listOrderSummary(order: ListOrder): string {
  return LIST_ORDER_OPTIONS.find((option) => option.value === order)!.summary;
}
