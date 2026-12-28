// Dates and times sent to an AFDate or AFTime field: read in the field's own pattern, as ISO 8601, with a month's
// name, or as three numbers, and written in the field's pattern. Three numbers whose first two could each be the
// month read two ways unless the pattern itself orders them the same way, so "03/04/2027" sent to a dd-mmm-yyyy
// field is refused with both readings. Two-digit years are 20yy.

export interface DateValue {
  readonly y: number;
  readonly m: number;
  readonly d: number;
}
export interface TimeValue {
  readonly h: number;
  readonly min: number;
  readonly s: number;
}
export type DateRead =
  | { readonly ok: true; readonly date: DateValue }
  | { readonly ok: false; readonly readings: readonly DateValue[] };

const MONTHS = [
  "january",
  "february",
  "march",
  "april",
  "may",
  "june",
  "july",
  "august",
  "september",
  "october",
  "november",
  "december",
];
const TOKEN = /yyyy|yy|mmmm|mmm|mm|m|dd|d|HH|H|hh|h|MM|ss|tt/gu;

function real(y: number, m: number, d: number): DateValue | null {
  if (!Number.isInteger(y) || m < 1 || m > 12 || d < 1) return null;
  const at = new Date(Date.UTC(y, m - 1, d));
  return at.getUTCMonth() === m - 1 && at.getUTCDate() === d ? { y, m, d } : null;
}

/** Two figures name a year of this century up to 49, and of the last from 50 on, as Acrobat's date fields read them. */
const year = (text: string): number => (text.length > 2 ? Number(text) : Number(text) + (Number(text) < 50 ? 2000 : 1900));

function monthNamed(text: string): number {
  const t = text.toLowerCase().replace(/\.$/u, "");
  if (t.length < 3) return 0;
  return MONTHS.findIndex((name) => name.startsWith(t)) + 1;
}

const escape = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");

/** The pattern as a regular expression, with the token each group reads. */
function patternRegex(pattern: string): { re: RegExp; parts: string[] } {
  let re = "^";
  const parts: string[] = [];
  let at = 0;
  for (const m of pattern.matchAll(TOKEN)) {
    re += escape(pattern.slice(at, m.index));
    const t = m[0];
    parts.push(t);
    if (t === "yyyy") re += "(\\d{4})";
    else if (t === "mmmm" || t === "mmm") re += "([A-Za-z]+\\.?)";
    else if (t === "tt") re += "([AaPp][Mm])";
    else re += t.length === 2 ? "(\\d{2})" : "(\\d{1,2})";
    at = m.index + t.length;
  }
  return { re: new RegExp(`${re}${escape(pattern.slice(at))}$`, "u"), parts };
}

/** A date and time read exactly in the field's pattern, or null. */
export function byPattern(
  text: string,
  pattern: string,
): { date: DateValue | null; time: TimeValue | null } | null {
  const { re, parts } = patternRegex(pattern);
  const got = re.exec(text.trim());
  if (got === null) return null;
  let y = 2000;
  let m = 1;
  let d = 1;
  let h = 0;
  let min = 0;
  let s = 0;
  let pm: boolean | null = null;
  parts.forEach((t, i) => {
    const v = got[i + 1] ?? "";
    if (t === "yyyy" || t === "yy") y = year(v);
    else if (t === "mmmm" || t === "mmm") m = monthNamed(v);
    else if (t === "mm" || t === "m") m = Number(v);
    else if (t === "dd" || t === "d") d = Number(v);
    else if (/^[Hh]{1,2}$/u.test(t)) h = Number(v);
    else if (t === "MM") min = Number(v);
    else if (t === "ss") s = Number(v);
    else if (t === "tt") pm = v.toLowerCase().startsWith("p");
  });
  const hasDate = parts.some((t) => /^[ymd]/u.test(t));
  const hasTime = parts.some((t) => /^[HhMst]/u.test(t));
  const date = hasDate ? real(y, m, d) : null;
  if (hasDate && date === null) return null;
  const time = hasTime ? clock(h, min, s, pm) : null;
  if (hasTime && time === null) return null;
  return { date, time };
}

function clock(h: number, min: number, s: number, pm: boolean | null): TimeValue | null {
  if (min > 59 || s > 59) return null;
  if (pm === null) return h <= 23 ? { h, min, s } : null;
  if (h < 1 || h > 12) return null;
  return { h: (h % 12) + (pm ? 12 : 0), min, s };
}

/** A month named in words: "December 1, 2026", "1 Dec 2026", "01-Dec-26". */
function named(text: string): DateValue | null {
  const first = /^([A-Za-z]+\.?)\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{2}|\d{4})$/u.exec(text);
  if (first !== null)
    return real(year(first[3] ?? ""), monthNamed(first[1] ?? ""), Number(first[2]));
  const day = /^(\d{1,2})(?:st|nd|rd|th)?[\s-]+([A-Za-z]+\.?),?[\s-]+(\d{2}|\d{4})$/u.exec(text);
  return day === null ? null : real(year(day[3] ?? ""), monthNamed(day[2] ?? ""), Number(day[1]));
}

/** Whether a numeric pattern orders the month before the day, after it, or names the month in words. */
function numericOrder(pattern: string, sep: string): "md" | "dm" | null {
  if (/mmm/u.test(pattern) || !pattern.includes(sep)) return null;
  const m = pattern.search(/m/u);
  const d = pattern.search(/d/u);
  if (m < 0 || d < 0) return null;
  return m < d ? "md" : "dm";
}

function threeNumbers(text: string, pattern: string): DateRead | null {
  const got = /^(\d{1,2})([/.-])(\d{1,2})\2(\d{2}|\d{4})$/u.exec(text);
  if (got === null) return null;
  const a = Number(got[1]);
  const b = Number(got[3]);
  const y = year(got[4] ?? "");
  const md = real(y, a, b);
  const dm = real(y, b, a);
  const order = numericOrder(pattern, got[2] ?? "/");
  if (md !== null && (dm === null || a === b || order === "md")) return { ok: true, date: md };
  if (dm !== null && (md === null || order === "dm")) return { ok: true, date: dm };
  return { ok: false, readings: md === null || dm === null ? [] : [md, dm] };
}

/** The date a person sent, for a field whose pattern is `pattern`. */
export function readDate(sent: string, pattern: string): DateRead {
  const text = sent.trim().replace(/\s+/gu, " ");
  const own = byPattern(text, pattern);
  if (own?.date !== null && own?.date !== undefined && own.time === null)
    return { ok: true, date: own.date };
  const iso = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:T[\d:.]+Z?)?$/u.exec(text);
  if (iso !== null) {
    const date = real(Number(iso[1]), Number(iso[2]), Number(iso[3]));
    return date === null ? { ok: false, readings: [] } : { ok: true, date };
  }
  const word = named(text);
  if (word !== null) return { ok: true, date: word };
  return threeNumbers(text, pattern) ?? { ok: false, readings: [] };
}

/** A time a person sent: "14:30", "2:30 pm", "2:30:15PM". */
export function readTime(sent: string): TimeValue | null {
  const got = /^(\d{1,2})(?::(\d{2}))?(?::(\d{2}))?\s*([AaPp]\.?[Mm]\.?)?$/u.exec(sent.trim());
  if (got === null || (got[2] === undefined && got[4] === undefined)) return null;
  const pm = got[4] === undefined ? null : got[4].toLowerCase().startsWith("p");
  return clock(Number(got[1]), Number(got[2] ?? "0"), Number(got[3] ?? "0"), pm);
}

const pad = (n: number, width: number): string => String(n).padStart(width, "0");

function dateToken(t: string, date: DateValue): string | null {
  const name = MONTHS[date.m - 1] ?? "";
  const word = `${name.slice(0, 1).toUpperCase()}${name.slice(1)}`;
  switch (t) {
    case "yyyy":
      return pad(date.y, 4);
    case "yy":
      return pad(date.y % 100, 2);
    case "mmmm":
      return word;
    case "mmm":
      return word.slice(0, 3);
    case "mm":
      return pad(date.m, 2);
    case "m":
      return String(date.m);
    case "dd":
      return pad(date.d, 2);
    case "d":
      return String(date.d);
    default:
      return null;
  }
}

function timeToken(t: string, time: TimeValue): string {
  const twelve = time.h % 12 === 0 ? 12 : time.h % 12;
  switch (t) {
    case "HH":
      return pad(time.h, 2);
    case "H":
      return String(time.h);
    case "hh":
      return pad(twelve, 2);
    case "h":
      return String(twelve);
    case "MM":
      return pad(time.min, 2);
    case "ss":
      return pad(time.s, 2);
    default:
      return time.h < 12 ? "am" : "pm";
  }
}

/** A date and time written in the pattern; a token with no value given is written from midnight or 1 January. */
export function writePattern(
  pattern: string,
  date: DateValue | null,
  time: TimeValue | null,
): string {
  const d = date ?? { y: 2000, m: 1, d: 1 };
  const t = time ?? { h: 0, min: 0, s: 0 };
  return pattern.replace(TOKEN, (token) => dateToken(token, d) ?? timeToken(token, t));
}

/** True when the pattern holds an hour, a minute or a second. */
export const hasTime = (pattern: string): boolean =>
  [...pattern.matchAll(TOKEN)].some((m) => /^[HhMst]/u.test(m[0]));
