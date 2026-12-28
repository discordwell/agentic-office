// How the Excel of a person's country reads numbers and days in words, and writes them: the order of a date, the signs
// of a number, the months' names and the letters of a TEXT code. Excel takes them from the system it runs on, and the
// file does not say which that was. The habits come from the Unicode data JavaScript holds (Intl); the letters are
// those of Excel's own translations. What is not settled for a country is said to be so, and its cell is left for Excel.
import { namesIn, renderNumber, type Habits } from "../sml/index.ts";

export interface Region {
  readonly order: "dmy" | "mdy" | "ymd";
  /** The sign between a date's numbers: its own beside / and -, which every region reads. */
  readonly between: string;
  readonly decimal: "." | ",";
  /** What parts the thousands: a point, a comma, an apostrophe, or a space of any kind (" "). */
  readonly group: "." | "," | "'" | " ";
  readonly english: boolean;
  /** Each month's name and short name in small letters, by its number. */
  readonly months: ReadonlyMap<string, number>;
  readonly monthNames: readonly string[];
  /** From Sunday. */
  readonly dayNames: readonly string[];
  /** The code letters of day, month, year, hour, minute and second, small. */
  readonly letters: readonly [string, string, string, string, string, string] | null;
  /** The country's money, as its people write it. */
  readonly money: readonly string[];
  /** How it shows a cell by its number format. */
  readonly habits: Habits;
}

/** Whose Excel works a workbook out: its country's habits, and the day and time there as a serial, for TODAY and NOW. */
export interface Whose {
  /** Null for the United States. */
  readonly region: Region | null;
  /** Null for the engine's own clock. */
  readonly now: number | null;
}
export const AMERICAN: Whose = { region: null, now: null };

const DAY_MS = 86_400_000;
/** The year of the day it is, which a date written without one takes. */
export const yearOf = ({ now }: Whose, date1904: boolean): number =>
  new Date(now === null ? Date.now() : (date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)) + now * DAY_MS).getUTCFullYear();

/** Whether the Excel of a region writes numbers, days and truth values into a text otherwise than that of the United States. */
export const writesApart = (r: Region | null): r is Region => r !== null && !(r.english && r.decimal === "." && r.group === "," && r.between === "/");

const ENGLISH = ["d", "m", "y", "h", "m", "s"] as const;
const LETTERS: Readonly<Record<string, Region["letters"]>> = {
  en: ENGLISH,
  ja: ENGLISH,
  zh: ENGLISH,
  ko: ENGLISH,
  de: ["t", "m", "j", "h", "m", "s"],
  fr: ["j", "m", "a", "h", "m", "s"],
  it: ["g", "m", "a", "h", "m", "s"],
  es: ["d", "m", "a", "h", "m", "s"],
  pt: ["d", "m", "a", "h", "m", "s"],
  nl: ["d", "m", "j", "u", "m", "s"],
  da: ["d", "m", "å", "t", "m", "s"],
  nb: ["d", "m", "å", "t", "m", "s"],
  sv: ["d", "m", "å", "t", "m", "s"],
  fi: ["p", "k", "v", "t", "m", "s"],
  pl: ["d", "m", "r", "g", "m", "s"],
  cs: ["d", "m", "r", "h", "m", "s"],
};
/** The languages whose month and day names stand in a date as they stand alone. */
const NAMED: ReadonlySet<string> = new Set(["en", "de", "fr", "it", "es", "pt", "nl", "da", "nb", "sv"]);
const EURO = "AT BE CY DE EE ES FI FR GR HR IE IT LT LU LV MT NL PT SI SK BG".split(" ");
const MONEY: Readonly<Record<string, readonly string[]>> = {
  ...Object.fromEntries(EURO.map((c) => [c, ["€"]])),
  GB: ["£"],
  CH: ["CHF", "Fr."],
  LI: ["CHF"],
  SE: ["kr"],
  NO: ["kr"],
  DK: ["kr", "kr."],
  PL: ["zł"],
  CZ: ["Kč"],
  JP: ["¥"],
  CN: ["¥"],
  IN: ["₹"],
  US: ["$"],
  CA: ["$"],
  AU: ["$"],
  NZ: ["$"],
  MX: ["$"],
  BR: ["R$"],
};

/** TRUE and FALSE as Excel writes them in its languages; in those not named here they stay English. */
const TRUTHS: Readonly<Record<string, readonly [string, string]>> = {
  de: ["WAHR", "FALSCH"],
  fr: ["VRAI", "FAUX"],
  it: ["VERO", "FALSO"],
  es: ["VERDADERO", "FALSO"],
  pt: ["VERDADEIRO", "FALSO"],
  nl: ["WAAR", "ONWAAR"],
  da: ["SAND", "FALSK"],
  nb: ["SANN", "USANN"],
  sv: ["SANT", "FALSKT"],
  fi: ["TOSI", "EPÄTOSI"],
  pl: ["PRAWDA", "FAŁSZ"],
  cs: ["PRAVDA", "NEPRAVDA"],
};

const LATIN = { numberingSystem: "latn", calendar: "gregory", timeZone: "UTC" } as const;

/** Countries that go by other letters than those of the standard. */
const OTHERWISE: Readonly<Record<string, string>> = { UK: "GB", EL: "GR" };
/** Countries whose offices write in another language than most people at home speak. */
const WORKS_IN: Readonly<Record<string, string>> = { IN: "en", PK: "en", PH: "en", KE: "en" };

/** The code of a country's long date, "dddd, d. mmmm yyyy" in Germany. */
function longDateIn(tag: string): string {
  const parts = new Intl.DateTimeFormat(tag, { ...LATIN, dateStyle: "full" }).formatToParts(Date.UTC(2027, 0, 3));
  const codes: Readonly<Record<string, string>> = { weekday: "dddd", day: "d", month: "mmmm", year: "yyyy" };
  return parts.map((p) => codes[p.type] ?? p.value.replace(/\p{L}+/gu, (w) => `"${w}"`)).join("");
}

/**
 * The habits of a country, "DE", or of one of its languages, "fr-CH". Null for the United States, whose habits every
 * reading here takes where none is given; undefined for no country.
 */
export function regionFor(country: string): Region | null | undefined {
  const given = country.trim();
  const code = /^[a-z]{2}$/iu.test(given) ? (OTHERWISE[given.toUpperCase()] ?? given) : given;
  let locale: Intl.Locale;
  try {
    locale = new Intl.Locale(/^[a-z]{2}$/iu.test(code) ? `${WORKS_IN[code.toUpperCase()] ?? "und"}-${code}` : code).maximize();
  } catch {
    return undefined;
  }
  const { language, region } = locale;
  const known = region !== undefined && new Intl.DisplayNames("en", { type: "region", fallback: "none" }).of(region) !== undefined;
  if (!known || (/^[a-z]{2}$/iu.test(code) && region !== code.toUpperCase())) return undefined;
  if (region === "US" && language === "en") return null;
  const tag = `${language}-${region}`;
  const date = new Intl.DateTimeFormat(tag, { ...LATIN, year: "numeric", month: "2-digit", day: "2-digit" }).formatToParts(0);
  const order = date.flatMap((p) => (p.type === "day" || p.type === "month" || p.type === "year" ? [p.type[0]] : [])).join("");
  const number = new Intl.NumberFormat(tag, { numberingSystem: "latn", useGrouping: "always", minimumFractionDigits: 1 }).formatToParts(1234567.5);
  const sign = (type: string): string => number.find((p) => p.type === type)?.value ?? "";
  const group = sign("group").replace("’", "'").replace(/\s/u, " ");
  const months = Array.from({ length: 12 }, (_, k) => Date.UTC(2027, k, 1));
  const names = namesIn(tag);
  const said = months.map((at) => new Intl.DateTimeFormat(tag, { ...LATIN, month: "short" }).format(at));
  const own = language === "no" ? "nb" : language;
  const between = date.find((p) => p.type === "literal")?.value.trim() || "/";
  return {
    order: order === "mdy" || order === "ymd" ? order : "dmy",
    between,
    decimal: sign("decimal") === "," ? "," : ".",
    group: group === "." || group === "," || group === "'" ? group : " ",
    english: language === "en",
    months: new Map([...names.months, ...names.shortMonths, ...said].map((n, k) => [n.toLowerCase().replace(/\.$/u, ""), (k % 12) + 1])),
    monthNames: NAMED.has(language) ? names.months : [],
    dayNames: NAMED.has(language) ? names.days : [],
    letters: LETTERS[own] ?? null,
    money: MONEY[region ?? ""] ?? [],
    habits: {
      decimal: sign("decimal"),
      thousands: sign("group"),
      between,
      ...names,
      truths: TRUTHS[own] ?? ["TRUE", "FALSE"],
      shortDate: { dmy: "dd/mm/yyyy", mdy: "mm/dd/yyyy", ymd: "yyyy/mm/dd" }[order] ?? "dd/mm/yyyy",
      shortTime: "hh:mm",
      longDate: longDateIn(tag),
      longTime: "hh:mm:ss",
    },
  };
}

const escaped = (s: string): string => s.replace(/[$()*+.?[\\\]^{|}]/gu, "\\$&");

/** A number in the region's signs as one in those of the United States; null where it is none. */
function numberIn(t: string, r: Region): string | null {
  const g = r.group === " " ? "[ \u00a0\u202f]" : r.group === "'" ? "['’]" : escaped(r.group);
  const money = r.money.length === 0 ? "" : `(?:${r.money.map(escaped).join("|")})`;
  const digits = String.raw`(\d{1,3}(?:${g}\d{3})+|\d+)(?:${escaped(r.decimal)}(\d*))?|${escaped(r.decimal)}(\d+)`;
  const re = new RegExp(String.raw`^(\()?([-+])?${money === "" ? "" : `(${money}\\s*)?`}([-+])?(?:${digits})([eE][-+]?\d+)?(\s*%)?${money === "" ? "" : `(\\s*${money})?`}(\))?$`, "u");
  const m = re.exec(t);
  if (m === null) return null;
  const at = money === "" ? 3 : 4;
  const [open, first, before, second] = [m[1], m[2], money === "" ? undefined : m[3], m[at]];
  const [whole, part, alone, power, percent] = [m[at + 1], m[at + 2], m[at + 3], m[at + 4], m[at + 5]];
  const after = money === "" ? undefined : m[at + 6];
  const close = m[money === "" ? at + 6 : at + 7];
  if ((open === undefined) !== (close === undefined) || (first !== undefined && second !== undefined)) return null;
  if ((before !== undefined && after !== undefined) || (open !== undefined && (first ?? second) !== undefined)) return null;
  const sign = open !== undefined || (first ?? second) === "-" ? "-" : "";
  const int = (whole ?? "0").replace(/\D/gu, "");
  return `${sign}${int}${(part ?? alone ?? "") === "" ? "" : `.${part ?? alone}`}${power ?? ""}${percent === undefined ? "" : "%"}`;
}

/** Days of a month in any year that has the most of them. */
const LONGEST = [31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];

/** A day in the region's order as one in that of the United States, or a time as it is; null where it is neither. */
function momentIn(t: string, r: Region, year: number): string | null {
  const [, date = "", time = ""] = /^(.*?)((?:^|\s+)\d{1,2}:\d{2}(?::\d{2})?)?$/su.exec(t) ?? [];
  if (date === "") return time === "" ? null : t;
  const sign = r.between === "." ? "[./-]" : "[/-]";
  const n = new RegExp(String.raw`^(\d{1,4})(${sign})\s?(\d{1,2})(?:\2\s?(\d{1,4}))?${r.between === "." ? "\\.?" : ""}$`, "u").exec(date);
  const w = /^(\d{1,2})\.?[ -]([^\d\s.-]+)\.?(?:[ -](\d{2}|\d{4}))?$/u.exec(date);
  const said = (y: string, m: number, d: number): string | null =>
    m >= 1 && m <= 12 && d >= 1 && d <= (LONGEST[m - 1] ?? 0) ? `${m}/${d}/${y}${time}` : null;
  if (w !== null) {
    const month = r.months.get((w[2] ?? "").toLowerCase());
    return month === undefined ? null : said(w[3] ?? String(year), month, Number(w[1]));
  }
  if (n === null) return null;
  const [a = "", b = "", c] = [n[1], n[3], n[4]];
  if (a.length === 4) return c === undefined || c.length > 2 ? null : said(a, Number(b), Number(c));
  if (a.length === 3 || r.order === "ymd" || c?.length === 1 || c?.length === 3) return null;
  const [day, month] = r.order === "dmy" ? [a, b] : [b, a];
  return said(c ?? String(year), Number(month), Number(day));
}

/** A text the region reads as a number, a day or a time, as the United States write it; null where it reads none here. */
export function inUnitedStates(text: string, r: Region, year: number): string | null {
  const t = text.trim();
  return numberIn(t, r) ?? momentIn(t, r, year);
}

/** A number as the region writes it into a text of its own accord; null where Excel turns to powers of ten. */
export function writtenIn(n: number, r: Region): string | null {
  const s = String(Number(n.toPrecision(15)));
  return s.includes("e") ? null : s.replace(".", r.decimal);
}

/** A TEXT code's pieces: a run of one letter, words that stand as they are, and any other sign. */
const PIECE = /"[^"]*"|\\.|\[[^\]]*\]|(\p{L})\1*|[^"\\[\p{L}]/giu;

/** What TEXT writes for a number and a code in the region's own letters and signs; null where that is not settled. */
export function textIn(n: number, code: string, r: Region, date1904: boolean): string | null {
  if (r.letters === null || code.trim() === "") return null;
  const pieces = code.match(PIECE) ?? [];
  if (pieces.join("") !== code) return null;
  const words = pieces.filter((p) => /^["\\]/u.test(p));
  const letters = pieces.filter((p) => /^\p{L}/u.test(p));
  const isDate = letters.some((p) => r.letters?.includes(p[0]?.toLowerCase() ?? "") === true);
  if (pieces.some((p) => p.startsWith("["))) return null;
  if (!isDate) return letters.every((p) => /^e$/iu.test(p)) && !words.some((w) => /[.,]/u.test(w)) ? digitsIn(n, code, r) : null;
  // The sign / stands for the region's own between a date's numbers.
  if (code.includes("/") && r.between !== "/") return null;
  const day = new Date((date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)) + Math.floor(n) * 86_400_000);
  const us: string[] = [];
  for (const p of pieces) {
    if (!/^\p{L}/u.test(p)) {
      us.push(p);
      continue;
    }
    const k = r.letters.indexOf(p[0]?.toLowerCase() ?? "");
    const letter = ENGLISH[k];
    if (letter === undefined) return null;
    if (p.length > 2 && !r.english && (letter === "m" || letter === "d")) {
      const name = letter === "m" ? r.monthNames[day.getUTCMonth()] : r.dayNames[day.getUTCDay()];
      if (p.length !== 4 || name === undefined) return null;
      us.push(`"${name}"`);
    } else us.push(letter.repeat(p.length));
  }
  return shownBy(n, us.join(""), date1904);
}

const shownBy = (n: number, code: string, date1904: boolean): string | null => {
  const shown = renderNumber({ kind: "number", n }, code, date1904);
  return "shown" in shown ? shown.shown : null;
};

function digitsIn(n: number, code: string, r: Region): string | null {
  if (r.decimal === "." && r.group === ",") return shownBy(n, code, false);
  const swap: Readonly<Record<string, string>> = { [r.decimal]: ".", [r.group]: "," };
  // Which space parts a country's thousands is the system's to say.
  if (r.group === " " && /[#0?][ \u00a0\u202f][#0?]/u.test(code)) return null;
  if (r.group !== "." && r.decimal !== "." && code.includes(".")) return null;
  const shown = shownBy(n, code.replace(/[.,']/gu, (c) => swap[c] ?? c), false);
  return shown?.replace(/[.,]/gu, (c) => (c === "." ? r.decimal : r.group)) ?? null;
}
