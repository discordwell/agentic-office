// The paragraph properties the tools read and set: spacing before and after, line spacing, keep with next, alignment
// (ECMA-376 17.3.1.33) and the indent, as one w:pPr states them and as a style chain resolves them over the document
// defaults (styles.ts styleParaProps), each attribute on its own, the last level winning. The border's sides each on
// its own too, and the fill.
import type { ParaSetEffect } from "@agentic-office/contracts";
import type { ParagraphBorder } from "@agentic-office/types";
import { attr, child, intAttr, toggleOn, type Named } from "../wml/names.ts";
import { readBorders, type Borders } from "./borders.ts";
import { hexOf } from "./hex.ts";

export type LineRule = "auto" | "exact" | "atLeast";

/** In twentieths of a point, except `line` under rule "auto": 240ths of a line. `first`: firstLine, or -hanging. */
export interface ParaProps {
  readonly before?: number;
  readonly after?: number;
  readonly line?: number;
  readonly lineRule?: LineRule;
  /** w:contextualSpacing: no space between it and a paragraph of its style beside it. */
  readonly close?: boolean;
  readonly keepNext?: boolean;
  /** w:keepLines: the paragraph's lines stay on one page. */
  readonly keepLines?: boolean;
  /** w:pageBreakBefore: the paragraph starts a new page. */
  readonly pageBreak?: boolean;
  /** w:jc's value: "left", "center", "right", "both", "start", "end" and the others of ST_Jc. */
  readonly align?: string;
  /** w:bidi: the paragraph runs from right to left, and w:jc's left and right are its right and left edges. */
  readonly bidi?: boolean;
  readonly left?: number;
  readonly right?: number;
  readonly first?: number;
  /** The border's sides stated, each on its own. */
  readonly borders?: Borders;
  /** The fill, upper-case hex, or "none". */
  readonly fill?: string;
  /** Measures that Word goes by in place of the length beside them while they are not 0, each by its attribute. */
  readonly counted?: Counted;
}

/** Automatic spacing (1 or 0), and spacing and indents counted in hundredths of a line or a character. */
export type Counted = Readonly<Partial<Record<(typeof COUNTED)[keyof typeof COUNTED][number], number>>>;
/** The attributes that go before each length. */
export const COUNTED = {
  before: ["beforeAutospacing", "beforeLines"],
  after: ["afterAutospacing", "afterLines"],
  left: ["leftChars", "startChars"],
  right: ["rightChars", "endChars"],
  first: ["firstLineChars", "hangingChars"],
} as const;

/** What of `counted` goes before the length `k`. */
export const countedFor = (counted: Counted | undefined, k: keyof typeof COUNTED): readonly (keyof Counted)[] =>
  COUNTED[k].filter((name) => (counted?.[name] ?? 0) !== 0);

function countedIn(n: Named, el: number, of: readonly (keyof typeof COUNTED)[]): Counted {
  const out: { -readonly [K in keyof Counted]: number } = {};
  for (const name of of.flatMap((k) => COUNTED[k])) {
    const v = el < 0 ? undefined : attr(n, el, "w", name);
    if (v !== undefined) out[name] = /^(?:on|true)$/iu.test(v) ? 1 : Number.parseInt(v, 10) || 0;
  }
  return out;
}

/** A paragraph's sides, in w:pBdr's order. */
const EDGES = ["top", "left", "bottom", "right"] as const;

type Mutable<T> = { -readonly [K in keyof T]: T[K] };
const RULES: ReadonlySet<string> = new Set(["auto", "exact", "atLeast"]);

/** The first of the attributes that is an integer. */
const intOf = (n: Named, el: number, names: readonly string[]): number | undefined => {
  for (const name of names) {
    const v = intAttr(n, el, "w", name);
    if (v !== null) return v;
  }
  return undefined;
};

/** What one w:pPr (-1: none) states of these properties. */
export function readParaProps(n: Named, pPr: number): ParaProps {
  const out: Mutable<ParaProps> = {};
  if (pPr < 0) return out;
  const spacing = child(n, pPr, "w:spacing");
  if (spacing >= 0) {
    const set = <K extends "before" | "after" | "line">(k: K, v: number | undefined): void => {
      if (v !== undefined) out[k] = v;
    };
    set("before", intOf(n, spacing, ["before"]));
    set("after", intOf(n, spacing, ["after"]));
    set("line", intOf(n, spacing, ["line"]));
    const rule = attr(n, spacing, "w", "lineRule");
    if (rule !== undefined && RULES.has(rule)) out.lineRule = rule as LineRule;
  }
  const close = child(n, pPr, "w:contextualSpacing");
  if (close >= 0) out.close = toggleOn(n, close);
  const keep = child(n, pPr, "w:keepNext");
  if (keep >= 0) out.keepNext = toggleOn(n, keep);
  const lines = child(n, pPr, "w:keepLines");
  if (lines >= 0) out.keepLines = toggleOn(n, lines);
  const page = child(n, pPr, "w:pageBreakBefore");
  if (page >= 0) out.pageBreak = toggleOn(n, page);
  const jc = attr(n, child(n, pPr, "w:jc"), "w", "val");
  if (jc !== undefined) out.align = jc;
  const bidi = child(n, pPr, "w:bidi");
  if (bidi >= 0) out.bidi = toggleOn(n, bidi);
  const bdr = child(n, pPr, "w:pBdr");
  if (bdr >= 0) out.borders = readBorders(n, bdr);
  const shd = child(n, pPr, "w:shd");
  if (shd >= 0) out.fill = fillOf(n, shd);
  const ind = child(n, pPr, "w:ind");
  if (ind >= 0) {
    const left = intOf(n, ind, ["left", "start"]);
    const right = intOf(n, ind, ["right", "end"]);
    const hanging = intOf(n, ind, ["hanging"]);
    const first = hanging === undefined ? intOf(n, ind, ["firstLine"]) : -hanging;
    if (left !== undefined) out.left = left;
    if (right !== undefined) out.right = right;
    if (first !== undefined) out.first = first;
  }
  const counted = { ...countedIn(n, spacing, ["before", "after"]), ...countedIn(n, ind, ["left", "right", "first"]) };
  if (Object.keys(counted).length > 0) out.counted = counted;
  return out;
}

const TURNED: ReadonlyMap<string, "left" | "right"> = new Map([
  ["left", "right"],
  ["start", "right"],
  ["right", "left"],
  ["end", "left"],
]);

/** w:jc's value `jc` as the page shows it, or an edge of the page as w:jc names it: turned over in a `bidi` paragraph. */
export const edgeOf = <T extends string>(jc: T, bidi: boolean | undefined): T | "left" | "right" =>
  bidi === true ? (TURNED.get(jc) ?? jc) : jc;

/** A w:shd's fill, upper-case hex; auto or none is no fill: "none". A paragraph's and a cell's alike. */
function fillOf(n: Named, shd: number): string {
  const fill = (hexOf(attr(n, shd, "w", "fill")) ?? "auto").toUpperCase();
  return fill === "AUTO" || attr(n, shd, "w", "val") === "nil" ? "none" : fill;
}

/** Table cell `tc`'s own fill, its w:tcPr's w:shd as fillOf reads it. */
export function cellFill(n: Named, tc: number): string {
  const shd = child(n, child(n, tc, "w:tcPr"), "w:shd");
  return shd < 0 ? "none" : fillOf(n, shd);
}

/** `over` stated over `base`, property by property; a border side by side. */
export const mergePara = (base: ParaProps, over: ParaProps): ParaProps => {
  const both = { ...base, ...over };
  const merged = base.counted === undefined || over.counted === undefined ? both : { ...both, counted: { ...base.counted, ...over.counted } };
  return base.borders === undefined || over.borders === undefined
    ? merged
    : { ...merged, borders: { ...base.borders, ...over.borders } };
};

/** The border the sides draw, as one word, and its colour: the first drawn side's. */
export function borderOf(p: ParaProps): {
  readonly sides: ParagraphBorder | "other";
  readonly color: string;
} {
  const drawn = EDGES.filter((s) => {
    const val = p.borders?.[s]?.val;
    return val !== undefined && val !== "nil" && val !== "none";
  });
  const first = drawn[0] === undefined ? undefined : p.borders?.[drawn[0]];
  const color = (first?.color ?? "auto").toUpperCase();
  return { sides: KINDS[drawn.join(" ")] ?? "other", color };
}

/** The sides each border kind draws, as borderOf joins them. */
const KINDS: Readonly<Record<string, ParagraphBorder>> = {
  "": "none",
  "top left bottom right": "box",
  top: "top",
  bottom: "bottom",
  left: "left",
};

/** The looks a paragraph format names that `holds` checks; null: the paragraph's own taken off (ownLeft). */
type LookSet = Pick<
  ParaSetEffect,
  "before" | "after" | "line" | "close" | "keepNext" | "keepLines" | "pageBreak" | "align" | "border" | "shade"
>;
/** Each look a paragraph format names, by the property its own value is. */
const OWN: { readonly [K in keyof LookSet]-?: keyof ParaProps } = {
  before: "before",
  after: "after",
  line: "line",
  close: "close",
  keepNext: "keepNext",
  keepLines: "keepLines",
  pageBreak: "pageBreak",
  align: "align",
  border: "borders",
  shade: "fill",
};

/** True when a paragraph's own properties still state a look `set` takes off. */
export const ownLeft = (own: ParaProps, set: LookSet): boolean =>
  (Object.keys(OWN) as (keyof LookSet)[]).some((k) => set[k] === null && own[OWN[k]] !== undefined);

/** True when `now` has the border and fill `set` names; a border of no sides has no colour to match. */
function looksHold(now: ParaProps, set: LookSet): boolean {
  const border = borderOf(now);
  const want = set.border ?? null;
  const bordered =
    want === null ||
    (border.sides === want.sides &&
      (want.sides === "none" || border.color === want.color.toUpperCase()));
  const shade = set.shade ?? null;
  return bordered && (shade === null || (now.fill ?? "none") === shade);
}

/** ST_Jc values a reader takes for left alignment. */
const LEFT = new Set(["left", "start"]);

/**
 * True when `now` already has every value `set` names, `line` under rule auto; no alignment reads as left. A look
 * taken off holds whatever the style gives: ownLeft asks the paragraph's own.
 */
export function holds(now: ParaProps, set: LookSet): boolean {
  const align = now.align === undefined || LEFT.has(now.align) ? "left" : now.align;
  const has = <T>(want: T | null | undefined, is: T): boolean =>
    want === undefined || want === null || is === want;
  return (
    looksHold(now, set) &&
    has(set.pageBreak, now.pageBreak === true) &&
    has(set.keepLines, now.keepLines === true) &&
    has(set.before, countedFor(now.counted, "before").length > 0 ? -1 : (now.before ?? 0)) &&
    has(set.after, countedFor(now.counted, "after").length > 0 ? -1 : (now.after ?? 0)) &&
    has(set.line, (now.lineRule ?? "auto") === "auto" ? (now.line ?? 240) : -1) &&
    has(set.close, now.close === true) &&
    has(set.keepNext, now.keepNext === true) &&
    has<string>(set.align, align)
  );
}

/** True when a style's `now` states every indent `want` names. */
export const indentHolds = (now: ParaProps, want: ParaSetEffect["indent"]): boolean =>
  (["left", "right", "first"] as const).every((k) => want?.[k] === undefined || (now[k] === want[k] && countedFor(now.counted, k).length === 0));

/** True when the indent is not zero on some side or on the first line. */
export const indented = (p: ParaProps): boolean =>
  (p.left ?? 0) !== 0 || (p.right ?? 0) !== 0 || (p.first ?? 0) !== 0;
