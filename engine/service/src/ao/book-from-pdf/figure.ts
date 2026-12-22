// A printed figure taken apart: its sign, its currency, its digits and what parts them, its percent sign or unit. What
// a lone "," or "." before three digits means, thousands or a fraction, is its column's to say (column.ts).

/** How a figure says that it is below zero, or marks that it is above. */
export type Sign = "none" | "minus" | "inner" | "after" | "brackets" | "plus";

export interface Figure {
  readonly sign: Sign;
  /** What stands before the digits, a currency with its space: "£", "CHF ". */
  readonly before: string;
  /** What stands after them: " €", "%", " %", " kg". */
  readonly after: string;
  /** `after` is a unit's, which a column shares or leaves as words. */
  readonly unit: boolean;
  /** The digits and what parts them, as printed: "1,234.50". */
  readonly body: string;
}

/** A separator's meaning in a figure: what parts its thousands, what its fraction; "?" where the figure cannot say. */
export interface Parted {
  readonly whole: string;
  readonly fraction: string;
  readonly grouped: boolean;
  readonly point: "." | "," | null;
}

const CODES: ReadonlySet<string> = new Set(Intl.supportedValuesOf("currency"));
const BEFORE = /^(?:[A-Z]{1,2}\$|\p{Sc}|[A-Z]{3}|kr\.?|Rs\.?|Fr\.?)$/u;
const AFTER = /^(?:\p{Sc}|[A-Z]{3}|kr\.?|zł|Kč|Ft|lei)$/u;
const UNITS =
  /^(?:kg|g|mg|t|lbs?|oz|st|km|m|cm|mm|mi|miles|ft|in|yd|ha|acres?|l|L|ml|cl|gal|h|hrs?|hours?|mins?|minutes?|s|secs?|days?|weeks?|months?|years?|yrs?|k|K|M|mn|bn|kW|MW|GW|kWh|MWh|GWh|V|A|Hz|x|×|pts?|pp|ppm|pcs|°C|°F|m²|m³|km²)$/u;
const SHAPE =
  /^(?<open>\()?(?<first>[-+\u2212\u2013])?(?<before>[^\d\s.,()+\-\u2212\u2013]{1,3}\.?)?(?<gap>\s?)(?<inner>[-\u2212\u2013])?(?<body>[.,]\d+|\d(?:[\d.,'\u2019 ]*\d)?)(?<after>\s?[^\d\s.,()\-]{1,8}\.?)?(?<last>-)?(?<shut>\))?$/u;

/** The spaces a page sets between digits, as one plain space. */
export const plainSpaces = (s: string): string => s.replace(/[\s\u00a0\u2007-\u200a\u202f]+/gu, " ").trim();

const known = (word: string, form: RegExp): boolean => form.test(word) && (!/^[A-Z]{3}$/u.test(word) || CODES.has(word));

/** The sign the printed marks give; null where they give more than one. */
function signOf(marks: { open: boolean; first: string; inner: string; last: boolean }): Sign | null {
  const said: Sign[] = [
    ...(marks.open ? (["brackets"] as const) : []),
    ...(marks.first === "" ? [] : [marks.first === "+" ? ("plus" as const) : ("minus" as const)]),
    ...(marks.inner === "" ? [] : ["inner" as const]),
    ...(marks.last ? (["after"] as const) : []),
  ];
  return said.length > 1 ? null : (said[0] ?? "none");
}

/** A cell's words as a figure; null for any other words. */
export function figureOf(words: string): Figure | null {
  const g = SHAPE.exec(plainSpaces(words))?.groups;
  if (g === undefined || (g["open"] === undefined) !== (g["shut"] === undefined)) return null;
  const [before = "", after = ""] = [g["before"], g["after"]];
  const sign = signOf({ open: g["open"] !== undefined, first: g["first"] ?? "", inner: g["inner"] ?? "", last: g["last"] !== undefined });
  const end = after.trim();
  const unit = UNITS.test(end);
  if (sign === null || (before !== "" && !known(before, BEFORE))) return null;
  if (end !== "" && end !== "%" && !unit && !known(end, AFTER)) return null;
  // A space after a sign alone is a list's dash and its number.
  if (before === "" && (g["gap"] ?? "") !== "") return null;
  return { sign, before: before === "" ? "" : `${before}${g["gap"] ?? ""}`, after, unit: unit && end !== "", body: g["body"] ?? "" };
}

const GROUPS = /^(\d{1,3})(?:([.,'\u2019 ])\d{3})(?:\2\d{3})*(?:([.,])(\d+))?$/u;
const PLAIN = /^(\d*)(?:([.,])(\d+))?$/u;

/** A lone separator before three digits, which parts thousands or a fraction: "1,234". Not in "0.125" or "1,234.5". */
export const eitherWay = (body: string): boolean => /^[1-9]\d{0,2}[.,]\d{3}$/u.test(body);

/** The digits parted, a body that reads either way by `point`, the mark its column's fractions take; null for no number. */
export function partedOf(body: string, point: "." | "," | null): Parted | null {
  const lone = eitherWay(body);
  const grouped = lone && body.includes(point ?? "?") ? null : GROUPS.exec(body);
  if (grouped !== null && (!lone || point !== null)) {
    const [, , group = "", mark, fraction = ""] = grouped;
    if (group === mark) return null;
    const whole = body.slice(0, mark === undefined ? undefined : body.lastIndexOf(mark)).replace(/\D/gu, "");
    const opposite = group === "," ? "." : group === "." ? "," : null;
    return /^0\d/u.test(whole) ? null : { whole, fraction, grouped: true, point: (mark as "." | "," | undefined) ?? opposite };
  }
  if (lone && point === null) return null;
  const m = PLAIN.exec(body);
  if (m === null || /^0\d/u.test(m[1] ?? "")) return null;
  return { whole: m[1] ?? "", fraction: m[3] ?? "", grouped: false, point: (m[2] as "." | "," | undefined) ?? null };
}
