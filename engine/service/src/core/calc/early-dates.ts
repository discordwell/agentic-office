// The days before 1900-03-01 as Excel shows them in a TEXT code, which IronCalc 0.9.1 does not: it counts them a day
// early and has no day 0 of January 1900, no 29 February 1900. Excel's weekday runs on through them, day 1 a Sunday.

/** One part of a date in a code: d to dddd, m to mmmm, yy or yyyy. */
export const DATE_PART: RegExp = /d{1,4}(?!d)|m{1,4}(?!m)|y{4}(?!y)|y{2}(?!y)/iu;
/** Serial 61 is 1900-03-01. Below it Excel counts from a day 0 of January 1900 and through a 29 February 1900. */
export const FIRST_TRUE_SERIAL = 61;
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

/** A text as a formula writes it. */
export const quoted = (s: string): string => `"${s.replaceAll('"', '""')}"`;

/** Each part of a date's code for day `n`, 0 to 60 as Excel counts them, worked out from `n`. */
function earlyParts(n: string): Readonly<Record<string, string>> {
  const day = `IF(${n}<=31,${n},${n}-31)`;
  const weekday = (len: number): string =>
    `CHOOSE(MOD(${n}+6,7)+1,${DAYS.map((d) => quoted(d.slice(0, len))).join(",")})`;
  return {
    d: `TEXT(${day},"0")`,
    dd: `TEXT(${day},"00")`,
    ddd: weekday(3),
    dddd: weekday(9),
    m: `IF(${n}<=31,"1","2")`,
    mm: `IF(${n}<=31,"01","02")`,
    mmm: `IF(${n}<=31,"Jan","Feb")`,
    mmmm: `IF(${n}<=31,"January","February")`,
    yy: '"00"',
    yyyy: '"1900"',
  };
}

/** The text Excel shows for day `n`, 0 to 60, in a date code. */
export function earlyDate(n: string, code: string): string {
  const parts = earlyParts(n);
  const tokens = code.match(new RegExp(`${DATE_PART.source}|.`, "giu")) ?? [];
  return tokens.map((t) => parts[t.toLowerCase()] ?? quoted(t)).join("&");
}

/** The text Excel shows for one part of the date of day `n`, 0 on. */
export const dayPart = (n: string, part: string): string =>
  `IF(${n}<${FIRST_TRUE_SERIAL},${earlyParts(n)[part] ?? '""'},TEXT(${n},"${part}"))`;
