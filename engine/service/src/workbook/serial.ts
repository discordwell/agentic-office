// Excel serials and the contract's ISO text. A date is a whole serial counting days from the workbook's epoch; a
// datetime adds the day's fraction. In 1900, serial 60 is Excel's 29 February 1900, so a date from 1 March 1900
// counts from 30 December 1899 and an earlier one from 31 December 1899 (sml/numfmt-date.ts civilOf).
const DAY_MS = 86_400_000;
const DATE = /^(\d{4})-(\d{2})-(\d{2})$/u;
const INSTANT =
  /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?(?:Z|[+-]\d{2}:\d{2})?$/u;
function daysOf(y: number, m: number, d: number): number | null {
  const t = Date.UTC(y, m - 1, d);
  const back = new Date(t);
  if (back.getUTCFullYear() !== y || back.getUTCMonth() !== m - 1 || back.getUTCDate() !== d)
    return null;
  if (y > 9999 || t < Date.UTC(1900, 0, 1)) return null;
  const base = t < Date.UTC(1900, 2, 1) ? Date.UTC(1899, 11, 31) : Date.UTC(1899, 11, 30);
  return (t - base) / DAY_MS;
}

/** The 1900 serial of "2026-10-04", or null when the text is not a date Excel's serials hold. */
export function serialOfDate(text: string): number | null {
  const m = DATE.exec(text);
  return m === null ? null : daysOf(Number(m[1]), Number(m[2]), Number(m[3]));
}

/** The 1900 serial of "2026-10-04T09:30:00Z", its clock as the day's fraction; an offset is applied; null when not an instant. */
export function serialOfInstant(text: string): number | null {
  const m = INSTANT.exec(text);
  if (m === null) return null;
  const t = Date.parse(text.endsWith("Z") || /[+-]\d{2}:\d{2}$/u.test(text) ? text : `${text}Z`);
  if (Number.isNaN(t)) return null;
  const d = new Date(t);
  const days = daysOf(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
  if (days === null) return null;
  const secs = d.getUTCHours() * 3600 + d.getUTCMinutes() * 60 + d.getUTCSeconds();
  return days + secs / 86_400;
}

