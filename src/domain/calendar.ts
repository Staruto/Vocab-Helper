/** Local calendar dates for review scheduling; date-only values never shift timezone. */
export function localCalendarDay(date = new Date()): string {
  return `${String(date.getFullYear()).padStart(4, "0")}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
}

export function calendarDay(value: string): string {
  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) return value;
  const date = new Date(value);
  return Number.isNaN(date.getTime()) ? value.slice(0, 10) : localCalendarDay(date);
}

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

/** A calendar day in words, with the year only when it is not the current one. */
export function shortDay(day: string, today = localCalendarDay()): string {
  const [year, month, date] = day.split("-");
  return `${MONTHS[Number(month) - 1]} ${Number(date)}${year === today.slice(0, 4) ? "" : `, ${year}`}`;
}

export function addCalendarDays(day: string, days: number): string {
  const date = new Date(`${day}T00:00:00.000Z`);
  date.setUTCDate(date.getUTCDate() + days);
  return date.toISOString().slice(0, 10);
}

export const STARRED_REVIEW_DAYS = 60;
/** Long enough that a marked word is no longer in short-term memory. */
export const REVIEW_SOON_DAYS = 2;

export function reviewDeadline(lastTested: string, errorCount: number, starred = false): string {
  const day = calendarDay(lastTested);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day) || Number.isNaN(Date.parse(lastTested)) || addCalendarDays(day, 0) !== day) {
    throw new Error("Invalid last-tested date.");
  }
  return addCalendarDays(day, starred && errorCount === 0 ? STARRED_REVIEW_DAYS : [15, 7, 4, 1][errorCount]);
}
