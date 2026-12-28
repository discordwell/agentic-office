// Run properties: the six marks the projection shows, hidden text, and the other properties a reader would notice
// losing. Read from one w:rPr, and merged along the style chain (ECMA-376 17.7.2; resolve.ts combines the toggles).
import { attr, children, toggleOn, wVal, type Named } from "../wml/names.ts";
import { HIGHLIGHTS } from "@agentic-office/types";
import { hexOf } from "./hex.ts";
import { latinCopies, type LanguageSlot } from "./slots.ts";

/** The four font slots of w:rFonts (ECMA-376 17.3.2.26). */
export const FONT_SLOTS = ["ascii", "hAnsi", "eastAsia", "cs"] as const;
export type FontSlot = (typeof FONT_SLOTS)[number];
/** A slot's font: a typeface, or a theme font such as "majorHAnsi" that the theme has not resolved. */
export type FontRef = { readonly face: string } | { readonly theme: string };
export const THEME_ATTRS: Readonly<Record<FontSlot, string>> = {
  ascii: "asciiTheme",
  hAnsi: "hAnsiTheme",
  eastAsia: "eastAsiaTheme",
  cs: "cstheme",
};

/** A colour's theme link, as w:color states it beside the colour: the theme colour, and its shade or tint. */
export interface ThemeLink {
  readonly color: string;
  readonly shade?: string;
  readonly tint?: string;
}

export interface RunProps {
  readonly b?: boolean;
  readonly i?: boolean;
  readonly u?: boolean;
  readonly s?: boolean;
  readonly dstrike?: boolean;
  readonly vert?: "sup" | "sub" | "base";
  readonly vanish?: boolean;
  readonly color?: string;
  readonly sz?: string;
  /**
   * A typeface. Read from one w:rPr: the first of w:ascii, w:hAnsi and w:cs. Effective (resolve.ts): the Latin slot's
   * typeface through the theme, absent when no level names one or the theme lacks it.
   */
  readonly font?: string;
  /** Each slot's font as the levels state it, a theme attribute before the typeface beside it. */
  readonly fonts?: Readonly<Partial<Record<FontSlot, FontRef>>>;
  /** w:hint: signs that Latin and East Asian texts share are drawn as East Asian letters (marks/scripts.ts). */
  readonly hint?: "eastAsia";
  /** w:cs or w:rtl: every letter is drawn in the complex scripts' typeface. */
  readonly complex?: boolean;
  readonly highlight?: string;
  /** w:lang's w:val: the language of the run's Latin text, such as "en-US". */
  readonly lang?: string;
  /** w:lang's w:eastAsia and w:bidi: the language of its East Asian text and of its complex-script text. */
  readonly eastAsiaLang?: string;
  readonly bidiLang?: string;
}
type Mutable<T> = { -readonly [K in keyof T]: T[K] };

export interface RunPropsRead {
  readonly props: RunProps;
  readonly rStyle: string | null;
  /** Token index of a w:rPrChange, the pending format change of this run, or -1. */
  readonly change: number;
  /** Token index of a w:ins, w:del, w:moveFrom or w:moveTo, which mark a paragraph mark's revision, or -1. */
  readonly markRevision: number;
}

export const NO_PROPS: RunProps = {};

/** The toggle properties this reader keeps (ECMA-376 17.7.3 lists them), by element. */
export const TOGGLES: Readonly<Record<string, Toggle>> = {
  "w:b": "b",
  "w:i": "i",
  "w:strike": "s",
  "w:dstrike": "dstrike",
  "w:vanish": "vanish",
};
export type Toggle = "b" | "i" | "s" | "dstrike" | "vanish";
export const TOGGLE_KEYS: readonly Toggle[] = ["b", "i", "s", "dstrike", "vanish"];
const MARKERS: ReadonlySet<string> = new Set([...HIGHLIGHTS, "none"]);
/** The properties kept by their value, each as Word reads it: undefined for one that is none of its values. */
const VALUES: Readonly<Record<string, readonly ["color" | "sz" | "highlight", (v: string) => string | undefined]>> = {
  "w:color": ["color", hexOf],
  "w:sz": ["sz", (v) => v],
  "w:highlight": ["highlight", (v) => (MARKERS.has(v) ? v : undefined)],
};
const MARK_REVISIONS = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo"]);

function readOne(n: Named, c: number, out: Mutable<RunProps>): void {
  const name = n.name[c] ?? "";
  const toggle = TOGGLES[name];
  if (toggle !== undefined) {
    out[toggle] = toggleOn(n, c);
    return;
  }
  const value = VALUES[name];
  if (value !== undefined) {
    const [key, read] = value;
    const stated = wVal(n, c);
    const v = stated === undefined ? undefined : read(stated);
    if (v !== undefined) out[key] = v;
    return;
  }
  if (name === "w:u") out.u = (wVal(n, c) ?? "single") !== "none";
  else if (name === "w:vertAlign") {
    const v = wVal(n, c);
    out.vert = v === "superscript" ? "sup" : v === "subscript" ? "sub" : "base";
  } else if (name === "w:rFonts") readFonts(n, c, out);
  else if (name === "w:cs" || name === "w:rtl") out.complex = out.complex === true || toggleOn(n, c);
  else if (name === "w:lang") {
    const v = wVal(n, c);
    if (v !== undefined) out.lang = v;
    const eastAsia = attr(n, c, "w", "eastAsia");
    if (eastAsia !== undefined) out.eastAsiaLang = eastAsia;
    const bidi = attr(n, c, "w", "bidi");
    if (bidi !== undefined) out.bidiLang = bidi;
  }
}

function readFonts(n: Named, c: number, out: Mutable<RunProps>): void {
  const f = attr(n, c, "w", "ascii") ?? attr(n, c, "w", "hAnsi") ?? attr(n, c, "w", "cs");
  if (f !== undefined) out.font = f;
  const fonts: Partial<Record<FontSlot, FontRef>> = {};
  for (const slot of FONT_SLOTS) {
    const theme = attr(n, c, "w", THEME_ATTRS[slot]);
    const face = attr(n, c, "w", slot);
    if (theme !== undefined) fonts[slot] = { theme };
    else if (face !== undefined) fonts[slot] = { face };
  }
  if (Object.keys(fonts).length > 0) out.fonts = fonts;
  if (attr(n, c, "w", "hint") === "eastAsia") out.hint = "eastAsia";
}

/** Whether properties state a look of their own: what tells which slot draws a letter is none. */
export const statesLook = (p: RunProps): boolean =>
  Object.keys(p).some((k) => k !== "hint" && k !== "complex");

/** The properties of one w:rPr element, or none when rPr is -1. */
export function readRunProps(n: Named, rPr: number): RunPropsRead {
  if (rPr < 0) return { props: NO_PROPS, rStyle: null, change: -1, markRevision: -1 };
  const out: Mutable<RunProps> = {};
  let rStyle: string | null = null;
  let change = -1;
  let markRevision = -1;
  for (const c of children(n, rPr)) {
    const name = n.name[c] ?? "";
    if (name === "w:rStyle") rStyle = wVal(n, c) ?? null;
    else if (name === "w:rPrChange") change = c;
    else if (MARK_REVISIONS.has(name)) markRevision = c;
    else readOne(n, c, out);
  }
  return { props: out, rStyle, change, markRevision };
}

/** The language a w:lang slot gives text in these properties. */
export const langOf = (p: RunProps, slot: LanguageSlot): string | undefined =>
  slot === "val" ? p.lang : slot === "eastAsia" ? p.eastAsiaLang : p.bidiLang;

/**
 * The languages `own` names in `slots` besides the document's (`defaults`), by slot: what a style's line shows and
 * styles.md's "also marked" counts (core/constructs/marked.ts). A copy of its Latin language in another slot is no
 * second one.
 */
export function otherLanguages(
  own: RunProps,
  defaults: RunProps,
  slots: readonly LanguageSlot[],
): Map<LanguageSlot, string> {
  const out = new Map<LanguageSlot, string>();
  const copies = latinCopies(own.lang, (s) => langOf(own, s));
  for (const s of slots) {
    const tag = copies.includes(s) ? "" : (langOf(own, s) ?? "");
    if (tag !== "" && tag !== (langOf(defaults, s) ?? "")) out.set(s, tag);
  }
  return out;
}

/** `over` on `base`, last wins, the font slots one by one. Toggles across style kinds are resolve.ts'. */
export function mergeProps(base: RunProps, over: RunProps): RunProps {
  if (over === NO_PROPS) return base;
  if (base === NO_PROPS) return over;
  const merged = { ...base, ...over };
  if (base.fonts === undefined || over.fonts === undefined) return merged;
  return { ...merged, fonts: { ...base.fonts, ...over.fonts } };
}

/** The marks the projection shows for these effective properties, in a fixed order. */
export function marksOf(p: RunProps): readonly ("b" | "i" | "u" | "s" | "sup" | "sub")[] {
  const out: ("b" | "i" | "u" | "s" | "sup" | "sub")[] = [];
  if (p.b === true) out.push("b");
  if (p.i === true) out.push("i");
  if (p.u === true) out.push("u");
  if (p.s === true || p.dstrike === true) out.push("s");
  if (p.vert === "sup") out.push("sup");
  if (p.vert === "sub") out.push("sub");
  return out;
}

/** The direct properties other than the marks, as one comparable string; "" when there are none. */
export function otherSignature(p: RunProps): string {
  const parts: string[] = [];
  if (p.color !== undefined) parts.push(`color=${p.color}`);
  if (p.sz !== undefined) parts.push(`sz=${p.sz}`);
  if (p.font !== undefined) parts.push(`font=${p.font}`);
  if (p.highlight !== undefined) parts.push(`highlight=${p.highlight}`);
  return parts.join(";");
}

/** True when the direct properties carry a mark (b, i, u, strike, super- or subscript). */
export function hasDirectMark(p: RunProps): boolean {
  return (
    p.b === true ||
    p.i === true ||
    p.u === true ||
    p.s === true ||
    p.dstrike === true ||
    p.vert === "sup" ||
    p.vert === "sub"
  );
}
