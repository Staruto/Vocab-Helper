/** Rows a screen may draw. Ink clears and repaints the whole terminal once output reaches its full height. */
export function usableRows(terminalRows: number): number {
  return Math.max(1, terminalRows - 1);
}

/** First visible index of a list, keeping the focused item centered where possible. */
export function firstVisibleIndex(total: number, focused: number, viewport: number): number {
  return Math.max(0, Math.min(total - viewport, focused - Math.floor(viewport / 2)));
}

export function moreIndicator(first: number, viewport: number, total: number): string {
  return `${first > 0 ? "↑ more above" : ""}${first + viewport < total ? "  ↓ more below" : ""}`;
}
