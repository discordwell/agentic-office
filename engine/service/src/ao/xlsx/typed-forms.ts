// Typed text Excel reads as a time or as a whole number and a fraction, with the number format its form takes there:
// 07:30, 7:30 PM, 7 PM, hours past a day, 25:30, and 1 1/2. The other way round, a length of time of a day or more as
// its hours, and a number under a fraction's format as the fraction that typing reads.
import { formatCode, formatKind, renderNumber } from "../../core/sml/index.ts";

/** A typed form's number, and the number format Excel gives it in a cell that has none. */
export interface TypedForm {
  readonly n: number;
  readonly format: string;
}

const NO_FORMATS: ReadonlyMap<number, string> = new Map();
/** ECMA-376's built-in formats of these forms. */
const FORMAT = {
  time: formatCode(20, NO_FORMATS),
  timeSeconds: formatCode(21, NO_FORMATS),
  half: formatCode(18, NO_FORMATS),
  halfSeconds: formatCode(19, NO_FORMATS),
  hours: formatCode(46, NO_FORMATS),
  fraction: formatCode(12, NO_FORMATS),
  fractionTwo: formatCode(13, NO_FORMATS),
};

const DAY_S = 86_400;
const pad = (n: number): string => String(n).padStart(2, "0");
/** Seconds as hours and minutes, and seconds where they are not whole minutes: 19:30, 26:15:20. */
const clock = (seconds: number): string =>
  `${pad(Math.floor(seconds / 3600))}:${pad(Math.floor(seconds / 60) % 60)}${seconds % 60 === 0 ? "" : `:${pad(seconds % 60)}`}`;

/** Excel reads typed hours up to 9999, and am or pm after a space alone: 7:30PM is text to it. */
const CLOCK = /^(?<h>\d{1,4}):(?<m>\d{2})(?::(?<s>\d{2}))?(?:\s+(?<half>[ap])m?)?$/iu;
/** An hour alone needs the whole of am or pm: 5 A, a class or a flat, stays text, where Excel turns it into a time. */
const HOUR = /^(?<h>\d{1,2})\s+(?<half>[ap])m$/iu;
const FRACTION = /^(?<minus>-)?(?<whole>\d+) +(?<over>\d{1,2})\/(?<under>\d{1,2})$/u;

/** A time of day, or hours past a day; null for other text and for a time no clock shows, 7:75 or 13:30 PM. */
export function clockTyped(t: string): TypedForm | null {
  const { h, m = "0", s, half } = (CLOCK.exec(t) ?? HOUR.exec(t))?.groups ?? {};
  if (h === undefined || Number(m) > 59 || Number(s ?? 0) > 59) return null;
  if (half !== undefined && Number(h) > 12) return null;
  const hour = half === undefined ? Number(h) : (Number(h) % 12) + (half.toLowerCase() === "p" ? 12 : 0);
  const n = (hour * 3600 + Number(m) * 60 + Number(s ?? 0)) / DAY_S;
  if (n >= 1) return { n, format: FORMAT.hours };
  if (half !== undefined) return { n, format: s === undefined ? FORMAT.half : FORMAT.halfSeconds };
  return { n, format: s === undefined ? FORMAT.time : FORMAT.timeSeconds };
}

/** A whole number and a fraction, 1 1/2 or 0 3/4; null for other text, and for 3/4 alone, which Excel reads as a day. */
export function fractionTyped(t: string): TypedForm | null {
  const { minus, whole, over, under } = FRACTION.exec(t)?.groups ?? {};
  if (whole === undefined || over === undefined || under === undefined || Number(under) === 0) return null;
  const n = Number(whole) + Number(over) / Number(under);
  return { n: minus === undefined ? n : -n, format: under.length === 1 ? FORMAT.fraction : FORMAT.fractionTwo };
}

/** The time of day typed after a date, 9:30, 19:30:15 or 7:30 PM, as 19:30:15; text of another shape as it is. */
export function timeOfDay(t: string): string {
  const form = clockTyped(t);
  return form === null || form.n >= 1 ? t.padStart(5, "0") : clock(Math.round(form.n * DAY_S));
}

/** A time typed as Excel does not read it, 7:30PM, 7pm or 7.30 p.m., in the form it does; null for other text. */
export function timeMeant(text: string): string | null {
  const m = /^(\d{1,2})(?:[:.](\d{2})(?::(\d{2}))?)?\s*([ap])\.?m\.?$/iu.exec(text);
  if (m === null || clockTyped(text) !== null) return null;
  const meant = `${m[1]}:${m[2] ?? "00"}${m[3] === undefined ? "" : `:${m[3]}`} ${m[4]?.toUpperCase()}M`;
  return clockTyped(meant) === null ? null : meant;
}

/** A length of time of a day or more under a format whose hours count on, [h]:mm: 26:15. Null for any other number. */
export function hoursText(n: number, code: string): string | null {
  const seconds = Math.round(n * DAY_S);
  return seconds < DAY_S || !/\[h+\]/iu.test(code) || formatKind(code) !== "time" ? null : clock(seconds);
}

/** A number under a fraction's format as typing reads that very number, 1 1/2 or 0 3/4; null where the fraction rounds it. */
export function fractionText(n: number, code: string): string | null {
  const r = /[#?0]\s*\/\s*[#?\d]/u.test(code) ? renderNumber({ kind: "number", n }, code, false) : null;
  if (r === null || !("shown" in r)) return null;
  const shown = r.shown.trim().replace(/\s+/gu, " ").replace(/^(-?) ?(?=\d+\/)/u, (_, minus: string) => `${minus}0 `);
  return fractionTyped(shown)?.n === n ? shown : null;
}
