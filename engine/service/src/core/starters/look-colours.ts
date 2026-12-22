// The colours of a new deck's look: a main colour and a second one, each by a word or as six hex digits, made into a
// theme's twelve. The main colour gives the dark field of the title slide, the headings, the cards' and markers' colour
// and the pale tint under them; the second marks what to notice. Every pair of words reads at 4.5 to 1 where text is
// drawn in it; a main colour in hex digits is darkened to that where it must be, and a second one that is lost somewhere
// is named with one that shows (`lost`).
import { contrast } from "../checks/sheet-look.ts";

interface Main {
  readonly dark: string;
  readonly mid: string;
  readonly pale: string;
  readonly text: string;
  /** The second colour a deck takes that names none. */
  readonly second: SecondWord;
}

export type SecondWord =
  | "orange"
  | "gold"
  | "yellow"
  | "coral"
  | "red"
  | "pink"
  | "mint"
  | "lime"
  | "sky"
  | "sand"
  | "copper";
export const SECONDS: Readonly<Record<SecondWord, string>> = {
  orange: "E08A2E",
  gold: "E9B13B",
  yellow: "F4CB3A",
  coral: "F2836B",
  red: "F0644B",
  pink: "F08FB0",
  mint: "6FCF9F",
  lime: "B9D24A",
  sky: "7CC4E8",
  sand: "E6C79C",
  copper: "D9935F",
};

const main = (dark: string, mid: string, pale: string, text: string, second: SecondWord): Main => ({
  dark,
  mid,
  pale,
  text,
  second,
});
export type MainWord =
  | "navy"
  | "blue"
  | "teal"
  | "green"
  | "olive"
  | "brown"
  | "clay"
  | "red"
  | "pink"
  | "plum"
  | "violet"
  | "grey"
  | "black";
export const MAINS: Readonly<Record<MainWord, Main>> = {
  navy: main("14304A", "1F5C8A", "EAF0F5", "1C2430", "orange"),
  blue: main("12285A", "2557B8", "E9EFFA", "1A2133", "yellow"),
  teal: main("0E3B3A", "13706A", "E6F1EF", "1B2020", "coral"),
  green: main("1B3A29", "2F6B45", "E9F2EC", "1A211D", "gold"),
  olive: main("343A1C", "646E2A", "F1F3E5", "1E1F18", "copper"),
  brown: main("3B2A20", "7B5236", "F5EFE9", "29211C", "sand"),
  clay: main("4A2318", "A4492B", "F8EEE9", "2B201D", "sand"),
  red: main("4A1220", "A3243B", "F9ECEE", "2B1B1F", "gold"),
  pink: main("4A1538", "B0336F", "FAECF3", "2B1A24", "sand"),
  plum: main("38183D", "7A3B80", "F4ECF5", "261B28", "coral"),
  violet: main("2A1F55", "5B45A8", "EEECF8", "201C30", "yellow"),
  grey: main("2B3138", "4E5B68", "EFF1F3", "20242A", "yellow"),
  black: main("161616", "3A3A3A", "F2F2F2", "1A1A1A", "red"),
};

/** Text in a colour of the look is large or bold; WCAG 2 asks this of every text all the same. */
const READS = 4.5;
const WHITE = "FFFFFF";

interface Hsl {
  readonly h: number;
  readonly s: number;
  readonly l: number;
}
function hslOf(hex: string): Hsl {
  const [r = 0, g = 0, b = 0] = [0, 2, 4].map((i) => Number.parseInt(hex.slice(i, i + 2), 16) / 255);
  const [hi, lo] = [Math.max(r, g, b), Math.min(r, g, b)];
  const [d, l] = [hi - lo, (hi + lo) / 2];
  if (d === 0) return { h: 0, s: 0, l };
  const s = d / (1 - Math.abs(2 * l - 1));
  const turn = hi === r ? ((g - b) / d + 6) % 6 : hi === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return { h: turn * 60, s, l };
}
function hexOf({ h, s, l }: Hsl): string {
  const a = s * Math.min(l, 1 - l);
  const at = (n: number): string => {
    const k = (n + h / 30) % 12;
    const v = l - a * Math.max(-1, Math.min(k - 3, 9 - k, 1));
    return Math.round(v * 255).toString(16).padStart(2, "0");
  };
  return `${at(0)}${at(8)}${at(4)}`.toUpperCase();
}
/** `hex` made darker or lighter by its lightness alone until `ok`; as it is where it never is. */
function until(hex: string, step: number, ok: (hex: string) => boolean): string {
  const { h, s, l } = hslOf(hex);
  for (let at = l, now = hex; at > 0 && at < 1; at += step) {
    if (ok(now)) return now;
    now = hexOf({ h, s, l: at + step });
  }
  return hex;
}

/** A main colour this dark against white is the title slide's field itself, and the headings' colour a lighter one. */
const FIELD = 9;
/**
 * The theme colours a main colour in hex gives: the colour itself as the dark field or as the headings' and cards',
 * by how dark it is, and the other one of the two of its hue; one too light for white words on it is darkened.
 */
function mainOf(hex: string): Main {
  const { h, s } = hslOf(hex);
  const isField = contrast(hex, WHITE) >= FIELD;
  const mid = isField
    ? until(hex, 0.01, (c) => contrast(c, WHITE) <= 6.5)
    : until(hex, -0.01, (c) => contrast(c, WHITE) >= READS);
  return {
    dark: isField ? hex : until(mid, -0.01, (c) => contrast(c, WHITE) >= 12.5),
    mid,
    pale: hexOf({ h, s: Math.min(s, 0.4), l: 0.95 }),
    text: hexOf({ h, s: Math.min(s, 0.08), l: 0.12 }),
    second: "sand",
  };
}

/** Series colours a chart takes after the look's own two: those farthest round the colour wheel from them. */
const SERIES = ["2E8C7E", "7A5BA6", "C0504D", "C08A1E", "3A7CA5", "5C8A4E", "B0558C"] as const;
const apart = (a: string, b: string): number => {
  const d = Math.abs(hslOf(a).h - hslOf(b).h);
  return Math.min(d, 360 - d);
};
function series(taken: readonly string[]): string[] {
  const out: string[] = [];
  while (out.length < 3) {
    const far = (c: string): number => Math.min(...[...taken, ...out].map((t) => apart(t, c)));
    const next = [...SERIES].filter((c) => !out.includes(c)).sort((a, b) => far(b) - far(a))[0];
    if (next === undefined) break;
    out.push(next);
  }
  return out;
}

export type ThemeColours = readonly (readonly [slot: string, hex: string])[];
export interface LookColours {
  readonly colours: ThemeColours;
  /** Where the second colour is lost: as words on the title slide's dark field, or as a mark on white. */
  readonly lost: Lost | null;
}
export interface Lost {
  readonly on: "field" | "white";
  readonly ground: string;
  readonly contrast: number;
  /** The nearest colour of its hue that shows on both. */
  readonly better: string;
}

/** The least contrast at which a rule, a bar or a card of the second colour is seen on white. */
const SHOWS = 1.5;

function lostOn(mark: string, field: string): Lost | null {
  const [onField, onWhite] = [contrast(mark, field), contrast(mark, WHITE)];
  if (onField < READS)
    return { on: "field", ground: field, contrast: onField, better: until(mark, 0.01, (c) => contrast(c, field) >= READS) };
  if (onWhite < SHOWS)
    return { on: "white", ground: WHITE, contrast: onWhite, better: until(mark, -0.01, (c) => contrast(c, WHITE) >= SHOWS) };
  return null;
}

const isMain = (w: string): w is MainWord => Object.hasOwn(MAINS, w);
const isSecond = (w: string): w is SecondWord => Object.hasOwn(SECONDS, w);
const HEX: RegExp = /^#?([0-9a-f]{6})$/iu;

/** The word for a theme's main colour, its dark field and its accent1, or the one of the two asked for in hex digits. */
export function nameOfMain(dark: string, mid: string): string {
  const word = Object.entries(MAINS).find(([, m]) => m.dark === dark && m.mid === mid)?.[0];
  if (word !== undefined) return word;
  return mainOf(dark).mid === mid ? dark : mid;
}
/** The word for a theme's second colour, its accent2, or its hex digits. */
export const nameOfSecond = (mark: string): string =>
  Object.entries(SECONDS).find(([, hex]) => hex === mark)?.[0] ?? mark;

/** The theme's colours for a main colour and a second one, or the main colour's own; null where a word is none. */
export function coloursOf(first: string, second: string | null): LookColours | null {
  const hex = HEX.exec(first)?.[1]?.toUpperCase();
  const m = isMain(first) ? MAINS[first] : hex === undefined ? null : mainOf(hex);
  const own = second === null ? m?.second : second;
  if (m === null || own === undefined) return null;
  const mark = isSecond(own) ? SECONDS[own] : HEX.exec(own)?.[1]?.toUpperCase();
  if (mark === undefined) return null;
  const [third = "", fourth = "", fifth = ""] = series([m.mid, mark]);
  return {
    colours: [
      ["dk1", m.text],
      ["lt1", WHITE],
      ["dk2", m.dark],
      ["lt2", m.pale],
      ["accent1", m.mid],
      ["accent2", mark],
      ["accent3", third],
      ["accent4", fourth],
      ["accent5", fifth],
      ["accent6", "6B7A89"],
      ["hlink", m.mid],
      ["folHlink", fifth],
    ],
    lost: lostOn(mark, m.dark),
  };
}

/** The least contrast at which a shape in accent1 is seen on the title slide's field. */
const PARTED = 1.25;
/** Where a theme's dark field and its accent1 are nearly one colour: the slot to change and what to, as a look has it. */
export function onePair(dark: string, mid: string): { readonly slot: "dk2" | "accent1"; readonly hex: string } | null {
  if (contrast(dark, mid) >= PARTED) return null;
  const m = mainOf(dark);
  return m.dark === dark ? { slot: "accent1", hex: m.mid } : { slot: "dk2", hex: mainOf(mid).dark };
}

/** Words for a colour that are not the look's own, each with the one of its own it is nearest, as a main or a second. */
const NEAREST: Readonly<Record<string, readonly [main: MainWord, second: SecondWord]>> = {
  "dark blue": ["navy", "sky"],
  "light blue": ["blue", "sky"],
  "sky blue": ["blue", "sky"],
  navy: ["navy", "sky"],
  indigo: ["violet", "sky"],
  blue: ["blue", "sky"],
  sky: ["blue", "sky"],
  turquoise: ["teal", "mint"],
  aqua: ["teal", "mint"],
  teal: ["teal", "mint"],
  mint: ["teal", "mint"],
  emerald: ["green", "mint"],
  green: ["green", "mint"],
  sage: ["olive", "mint"],
  lime: ["green", "lime"],
  olive: ["olive", "lime"],
  chocolate: ["brown", "copper"],
  brown: ["brown", "copper"],
  sand: ["brown", "sand"],
  cream: ["brown", "sand"],
  ivory: ["brown", "sand"],
  beige: ["brown", "sand"],
  white: ["grey", "sand"],
  gold: ["brown", "gold"],
  yellow: ["brown", "yellow"],
  amber: ["brown", "gold"],
  mustard: ["brown", "gold"],
  copper: ["clay", "copper"],
  bronze: ["brown", "copper"],
  rust: ["clay", "copper"],
  terracotta: ["clay", "copper"],
  clay: ["clay", "copper"],
  orange: ["clay", "orange"],
  peach: ["clay", "coral"],
  coral: ["red", "coral"],
  burgundy: ["red", "red"],
  maroon: ["red", "red"],
  crimson: ["red", "red"],
  red: ["red", "red"],
  magenta: ["pink", "pink"],
  rose: ["pink", "pink"],
  pink: ["pink", "pink"],
  purple: ["violet", "pink"],
  lavender: ["violet", "pink"],
  plum: ["plum", "pink"],
  violet: ["violet", "pink"],
  charcoal: ["black", "sand"],
  slate: ["grey", "sand"],
  silver: ["grey", "sand"],
  gray: ["grey", "sand"],
  grey: ["grey", "sand"],
  black: ["black", "sand"],
};
const SHADE = /^(?:dark|deep|light|pale|bright|soft|warm|cool|muted|rich|forest|royal|dusty|burnt) /u;

/** A colour as someone may write it: its word in lower case, or its six hex digits; null where it is neither. */
export function colourWord(typed: string): string | null {
  const w = typed.trim().toLowerCase();
  const hex = HEX.exec(w)?.[1];
  if (hex !== undefined) return hex.toUpperCase();
  return [w, w.replace(SHADE, "")].find((x) => isMain(x) || isSecond(x) || Object.hasOwn(NEAREST, x)) ?? null;
}

/** The light and the bright colours, which mark something on a main colour and are none themselves. */
const MARKS: ReadonlySet<string> = new Set([
  ...Object.keys(SECONDS).filter((w) => !isMain(w)),
  "cream",
  "ivory",
  "beige",
  "white",
  "amber",
  "mustard",
  "peach",
  "silver",
]);
export const marksOnly = (w: string): boolean => MARKS.has(w);

/** The main colour a colour's word stands for, and the second one. */
export const asMain = (w: string): string => (HEX.test(w) || isMain(w) ? w : (NEAREST[w]?.[0] ?? w));
export const asSecond = (w: string): string => (HEX.test(w) || isSecond(w) ? w : (NEAREST[w]?.[1] ?? w));
/** The second colour of a main one that is given alone. */
export const secondOf = (main: string): string => (isMain(main) ? MAINS[main].second : "sand");
