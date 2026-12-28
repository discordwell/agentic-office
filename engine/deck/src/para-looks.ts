// How a piece's words are set, on its line in the words a document's styles use: `centered`, `line 1.2`, `6 pt before`
// and `6 pt after`. A line shows each that all its paragraphs with words have and their layout does not give them; a
// save sets it on every one of them, and one taken off goes, so that the layout's holds again (own-looks.ts).
import { hasText } from "@agentic-office/service/core/pieces";
import {
  declaredPara,
  effectivePara,
  type DeckModel,
  type EffectivePara,
  type PieceModel,
  type SlideModel,
  type Spacing,
} from "@agentic-office/service/core/pml";
import { q } from "./change.ts";
import type { SlideFit } from "./drawn.ts";

/** A key of deck.style's `set` that says how paragraphs are set. */
export type ParaLook = "align" | "lineSpacing" | "spaceBefore" | "spaceAfter";

interface Look {
  /** What it is called where a line shows none. */
  readonly name: string;
  /** How a line's fact of it starts, right or wrong. */
  readonly is: RegExp;
  /** The fact a line shows; null for a value it has no words for. */
  readonly shown: (p: EffectivePara) => string | null;
  /** What a fact sets; null for one no save writes. */
  readonly value: (fact: string) => string | number | null;
  /** How a line writes it. */
  readonly form: string;
  /** Why a fact with no value is none. */
  readonly why?: string;
  /** Whether two facts it shows look the same on the slide, where that is more than being the same. */
  readonly alike?: (a: string, b: string) => boolean;
  /** What a fact of it asks, in the receipt's words. */
  readonly said: (fact: string) => string;
}

const N = String.raw`\d+(?:\.\d+)?`;
const SIDES: Readonly<Record<string, string>> = {
  centered: "center",
  centred: "center",
  center: "center",
  "left-aligned": "left",
  left: "left",
  "right-aligned": "right",
  right: "right",
  justified: "justify",
};
const SHOWN = { l: "left-aligned", ctr: "centered", r: "right-aligned", just: "justified", dist: null } as const;

const round = (n: number, parts: number): number => Math.round(n * parts) / parts;
/** Points to the tenth: a converter's 11.99 is 12. */
const points = (n: number): number => round(n, 10);
/** The space before or after a paragraph in points; one in proportion to its size has no words on a line. */
const space = (s: Spacing, side: string): string | null => ("pts" in s ? `${points(s.pts)} pt ${side}` : null);
const spaceLook = (side: "before" | "after", of: (p: EffectivePara) => Spacing): Look => ({
  name: `space ${side}`,
  is: new RegExp(`^${N} pt ${side}$`, "u"),
  shown: (p) => space(of(p), side),
  value: (fact) => points(Number.parseFloat(fact)),
  form: `6 pt ${side}`,
  said: (fact) => `space ${side} its paragraphs set to ${points(Number.parseFloat(fact))} pt`,
  // A viewer sees no difference of less than half a point.
  alike: (a, b) => Math.abs(Number.parseFloat(a) - Number.parseFloat(b)) < 0.5,
});

/** More lines than this is a size in points, which a line's `line N` is not. */
const MOST_LINES = 9.99;
const lineOf = (fact: string): number | null => {
  const n = Number(new RegExp(`^line (${N})$`, "u").exec(fact)?.[1] ?? 0);
  return n > 0 && n <= MOST_LINES ? round(n, 100) : null;
};

export const PARA_LOOKS: Readonly<Record<ParaLook, Look>> = {
  align: {
    name: "alignment",
    is: new RegExp(`^(?:${Object.keys(SIDES).join("|")})$`, "u"),
    shown: (p) => SHOWN[p.align],
    value: (fact) => SIDES[fact] ?? null,
    form: "centered",
    said: (fact) => `words ${/^(?:left|right)$/u.test(fact) ? `${fact}-aligned` : fact.replace(/^cent.*/u, "centered")}`,
  },
  lineSpacing: {
    name: "line spacing",
    is: /^line (?:\d|exactly \d)/u,
    shown: (p) =>
      "pct" in p.lineSpacing ? `line ${round(p.lineSpacing.pct / 100, 100)}` : `line exactly ${points(p.lineSpacing.pts)} pt`,
    value: lineOf,
    form: "line 1.2",
    why: "a line's spacing is a multiple of single spacing",
    said: (fact) => `line spacing set to ${lineOf(fact) ?? ""}`,
  },
  spaceBefore: spaceLook("before", (p) => p.before),
  spaceAfter: spaceLook("after", (p) => p.after),
};

export const PARA_KEYS = Object.keys(PARA_LOOKS) as readonly ParaLook[];

/** What a fact asks of deck.style, its value as `set` takes it and the receipt's words; a string says why it is none. */
export function asksPara(k: ParaLook, fact: string): { readonly set: Readonly<Record<string, unknown>>; readonly what: string } | string {
  const { value, said, why, form } = PARA_LOOKS[k];
  const v = value(fact);
  return v === null ? `${q(fact)} is none a save writes: ${why ?? "it has no such value"}, as \`${form}\`` : { set: { [k]: v }, what: said(fact) };
}

/** Whether two facts of one kind ask the same: `left` and `left-aligned`. */
export const samePara = (k: ParaLook, a: string, b: string): boolean =>
  a === b || (PARA_LOOKS[k].value(a) !== null && PARA_LOOKS[k].value(a) === PARA_LOOKS[k].value(b));

/** A line's fact of kind `k`. */
export const paraFact = (facts: readonly string[], k: ParaLook): string | undefined =>
  facts.find((f) => PARA_LOOKS[k].is.test(f));

/** The one value of a list, null where it has several or none. */
const one = (xs: readonly (string | null)[]): string | null => (new Set(xs).size === 1 ? (xs[0] ?? null) : null);

interface Looks {
  readonly own: readonly string[];
  readonly given: readonly string[];
}

/** The facts of one piece's paragraphs with words, and those its layout gives them. */
export function paraLooks(deck: DeckModel, slide: SlideModel, path: readonly number[], p: PieceModel): Looks {
  const worded = (p.text?.paragraphs ?? []).flatMap((x, i) => (hasText(x) ? [i] : []));
  const [has, gives] = [effectivePara, declaredPara].map((of) => worded.map((i) => of(deck, slide, { piece: path }, i)));
  const each = PARA_KEYS.map((k) => {
    const { shown, alike = (a, b) => a === b } = PARA_LOOKS[k];
    const [now, given] = [(has ?? []).map(shown), (gives ?? []).map(shown)];
    const fact = one(now);
    return { own: fact !== null && given.some((g) => g === null || !alike(fact, g)) ? fact : null, given: one(given) };
  });
  const some = (xs: readonly (string | null)[]): string[] => xs.filter((x) => x !== null);
  return { own: some(each.map((x) => x.own)), given: some(each.map((x) => x.given)) };
}

/** A slide with its pieces, members included, each with its path. */
export interface PiecesOf {
  readonly slide: SlideModel;
  readonly all: readonly (readonly [PieceModel, readonly number[], ...unknown[]])[];
}

/** Each piece's own such facts, and by its anchor those its layout gives it, members included. */
export function paraFacts(
  deck: DeckModel,
  fits: readonly (PiecesOf | null)[],
  anchorOf: (p: PieceModel) => string | null,
): { readonly own: Map<PieceModel, readonly string[]>; readonly given: Map<string, readonly string[]> } {
  const [own, given] = [new Map<PieceModel, readonly string[]>(), new Map<string, readonly string[]>()];
  for (const sf of fits)
    for (const [p, path] of sf?.all ?? []) {
      const looks = sf === null ? null : paraLooks(deck, sf.slide, path, p);
      if (looks === null) continue;
      if (looks.own.length > 0) own.set(p, looks.own);
      const a = anchorOf(p);
      if (a !== null && looks.given.length > 0) given.set(a, looks.given);
    }
  return { own, given };
}
