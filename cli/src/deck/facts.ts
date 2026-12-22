// Each fact a piece's line may hold, and what a save makes of it: written, on the pieces it fits, or shown only, with
// what to write instead. The one rule over a line that stands is factsAsked: a fact the folder did not show there goes
// to what writes it or is refused by name, and one no row here knows is refused too, so none is passed over in silence.
// A fact ao works out (a fit, where words are drawn) asks nothing, and is named only where the line asks nothing else,
// as it comes with a line copied or typed from an older layout.
import { scriptFont, SCRIPTS } from "@agentic-office/contracts/marks";
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { IS_WAY } from "./arrow-points.ts";
import { isConnector } from "./arrows.ts";
import { q, type At, type Problem } from "./change.ts";
import { coloursGone, coloursStay, fillNamed } from "./diff-colours.ts";
import { CROP } from "./diff-crop.ts";
import { PARA_LOOKS } from "./para-looks.ts";

/** What a piece is to a fact: a table, a chart, a group, a picture, a connector, or a shape or placeholder of words. */
type Holder = "table" | "chart" | "group" | "picture" | "connector" | "words";

interface FactKind {
  /** What it sets or says; two facts of one kind on a line are two answers to one question. */
  readonly kind: string;
  readonly is: RegExp;
  /** The pieces a save writes it on; absent: it is shown only. */
  readonly on?: readonly Holder[];
  /** How the line writes one a save writes, in the words a refusal of two on a line takes. */
  readonly form?: string;
  /** ao works it out from the file, so a line without it, or with an older one, asks nothing. */
  readonly measured?: true;
  /** What to write instead, where a save does not write it. */
  readonly instead: string;
  /** Why a table's line takes none, where that is not its cells' colours. */
  readonly table?: string;
}

const MEASURED = { measured: true, instead: "" } as const;
const PARAS = {
  on: ["words"],
  instead: "",
  table: "whose columns keep the alignment and spacing they have: take it off the line",
} as const;
/** Where the colour of a chart's words goes. */
export const CHART_INK = "the colour of its words goes on a line under it, `text colour: bg1`";
const LINES_OF = "a save changes no other piece's outline";
const OWN_LINES = "each piece of a group has a line of its own under it: write it there";

/** A typeface of all the words, or of one script's letters. */
const FONTS = { on: ["words"], instead: "", table: "whose words keep the typeface they have: take it off the line" } as const;

const FACTS: readonly FactKind[] = [
  // Where ink lies, before the colours: `words over …` and `words drawn at …` name no colour.
  { kind: "ink", is: /^(?:words (?:drawn|over|under|run|\d+\.\d+ in above) |drawn |with a line more, |line breaks unsure here)/u, ...MEASURED },
  { kind: "runs through", is: /^runs through(?: \{|$)/u, ...MEASURED },
  { kind: "beside", is: /^beside(?: \{[a-z0-9]+\})?$/u, ...MEASURED },
  { kind: "fit", is: /^(?:fits\b|(?:may need|needs) \d)/u, ...MEASURED },
  { kind: "even lines", is: /^a ↵ before "/u, ...MEASURED },
  { kind: "under its place's size", is: /^\d+(?:\.\d+)? pt under its placeholder's /u, ...MEASURED },
  { kind: "rows' height", is: /^rows \d+(?:\.\d+)? in high$/u, ...MEASURED },
  { kind: "print colours", is: /^print colours \(CMYK\)/u, ...MEASURED },
  { kind: "size", is: /^text \d/u, on: ["words", "table", "chart"], form: "text … pt", instead: "" },
  { kind: "words", is: /^words (?:.+ on |[^\s,]+(?:, [^\s,]+)*$)/u, on: ["words"], form: "words … on …", instead: "" },
  { kind: "fill", is: /^(?:fill \S+|no fill)$/u, on: ["words"], form: "fill …", instead: "" },
  { kind: "outline", is: /^(?:outline \S|no outline$)/u, on: ["words", "picture", "connector"], form: "outline … pt …", instead: "" },
  { kind: "crop", is: CROP, on: ["picture"], form: "crop left …% top …% right …% bottom …%", instead: "" },
  { kind: "place in its box", is: /^anchored (?:top|middle|bottom)$/u, on: ["words"], form: "anchored middle", instead: "", table: "whose cells keep their words where they stand: take it off the line" },
  { kind: "link", is: /^link \S/u, on: ["words", "picture"], form: "link https://…", instead: "" },
  { kind: "alignment", is: PARA_LOOKS.align.is, ...PARAS },
  { kind: "line spacing", is: PARA_LOOKS.lineSpacing.is, ...PARAS },
  { kind: "space before", is: PARA_LOOKS.spaceBefore.is, ...PARAS },
  { kind: "space after", is: PARA_LOOKS.spaceAfter.is, ...PARAS },
  { kind: "widths", is: /^widths /u, on: ["table"], form: "widths … in", instead: "a new w on its line makes it wider" },
  { kind: "lines", is: /^(?:lines \S|no lines$)/u, on: ["table"], form: "lines … pt …", instead: LINES_OF },
  { kind: "cell fills", is: /^cell fills\b/u, on: ["table"], form: "cell fills …", instead: "write `fill X` on its line" },
  { kind: "cell text", is: /^cell text\b/u, on: ["table"], form: "cell text …", instead: "write `words X` on its line" },
  { kind: "header", is: /^no header\b/u, on: ["table"], form: "no header row marked", instead: "take it off the line" },
  { kind: "table style", is: /^(?:table style |no table style$)/u, instead: "a save keeps a table's style: give its cells their look with `cell fills row 1 accent1` and `cell text row 1 RRGGBB`" },
  { kind: "merged cells", is: /^merged cells /u, instead: "a save merges no cells and parts none" },
  { kind: "inset", is: /^inset [lrtb\d]/u, instead: "a save does not change a box's inset. For more room write a larger w on its line, a smaller `text N pt`, or fewer words" },
  { kind: "font", is: /^fonts? /iu, form: "font …", ...FONTS },
  ...SCRIPTS.map((s) => ({ kind: scriptFont(s), is: new RegExp(`^${scriptFont(s)}s? `, "iu"), form: `${scriptFont(s)} …`, ...FONTS })),
  { kind: "letter spacing", is: /^letter spacing /u, instead: "a save does not change the space between letters" },
  { kind: "line spacing cut", is: /^line spacing cut /u, instead: "it goes with the shrink a `⚑ shrunk to` line names" },
  { kind: "autofit", is: /^(?:autofit off$|shrinks text to fit)/u, instead: "a save does not change how a box fits its text: write a `text N pt` or an h that holds the words" },
  { kind: "language", is: /^languages? [a-z]{2,3}\b/u, instead: "a save marks new words in the deck's language, which deck.md's `language:` line sets" },
  { kind: "build", is: /^(?:builds |animated$)/u, instead: "a save keeps a slide's animations as they are" },
  { kind: "run", is: /^(?:elbow|curved|straight)$/u, on: ["connector"], form: "elbow", instead: "" },
  { kind: "dash", is: /^(?:dashed|dotted|solid)$/u, on: ["connector"], form: "dashed", instead: LINES_OF },
  { kind: "way", is: IS_WAY, on: ["connector"], form: "points left", instead: "" },
  { kind: "turn", is: /^turned -?\d/u, instead: "a save turns no piece" },
  { kind: "hidden piece", is: /^hidden$/u, instead: "a save hides no piece and shows none: delete its line, or hide the slide with `· hidden` on the slide's first line" },
  { kind: "kept", is: /^(?:kept as is\b|read only$|linked, not embedded$|WordArt$|vertical text$)/u, instead: "it says what the file holds, and no save changes it" },
  { kind: "unseen", is: /^(?:draws nothing\b|wholly off the slide\b|text under \d+ pt$|text in its own fill colour$)/u, ...MEASURED },
];

/** The kinds that name a typeface: of all the words, and of one script's letters. */
export const FONT_KINDS: readonly string[] = ["font", ...SCRIPTS.map((s) => scriptFont(s))];

/** The kinds of fact a save writes. */
export const WRITTEN: readonly string[] = FACTS.filter((k) => k.on !== undefined).map((k) => k.kind);

const rowOf = (fact: string): FactKind | null => FACTS.find((k) => k.is.test(fact)) ?? null;

/** Whether a line's clause is a fact a folder shows or a save takes there, by how it starts. */
export const isFact = (clause: string): boolean => rowOf(clause) !== null;

/** Whether two facts are of one kind, so that one takes the other's place on a line. */
export const sameKind = (a: string, b: string): boolean => rowOf(a) !== null && rowOf(a) === rowOf(b);

/** Whether a fact is one ao works out, which a line may leave out or hold an older one of. */
export const isMeasured = (fact: string): boolean => rowOf(fact)?.measured === true;

/** What a save writes of a fact, by its kind; null where it is shown only. */
export const kindOf = (fact: string): string | null => {
  const k = rowOf(fact);
  return k?.on === undefined ? null : k.kind;
};

const WRITES =
  "a save writes `text N pt`, `font X`, `centered`, `anchored middle`, `line 1.2`, `6 pt after`, `words X`, `fill X`, `outline 2 pt X` and `link https://…` on a piece's line, and a table's `widths`, `lines 1 pt RRGGBB`, `cell fills`, `cell text` and header mark. Take it off the line";

const holderOf = (p: PieceNode): Holder => {
  const has = (re: RegExp): boolean => p.label.split(" · ").some((x) => re.test(x));
  if (p.rows.length > 0) return "table";
  if (p.chart !== null || has(/^chart\b/u)) return "chart";
  if (p.members.length > 0 || has(/^group "/u)) return "group";
  if (has(/^picture "/u)) return "picture";
  return isConnector(p.label) ? "connector" : "words";
};

/** Whether a save writes a fact on a piece of `p`'s kind. */
export const isWrittenOn = (fact: string, p: PieceNode): boolean => rowOf(fact)?.on?.includes(holderOf(p)) === true;

/** Why fact `f`, of row `k`, is not written on a piece; `shown`: its line shows one of that kind. */
function whyOf(f: string, k: FactKind | null, holder: Holder, shown: boolean): string {
  if (k === null) return `${q(f)} is no fact a save writes: ${WRITES}`;
  if (k.on === undefined)
    return shown
      ? `${q(f)} is shown only: ${k.instead}`
      : `${q(f)} is no fact a save writes: ${k.instead}. Take it off the line`;
  if (k.kind === "link")
    return `${q(f)} is a shape's or a picture's: take it off the line, and write the link on words of the slide, as [words](https://…)`;
  if (holder === "group") return `${q(f)} is not a group's: ${OWN_LINES}`;
  if (holder === "table" && k.on.includes("words"))
    return k.table !== undefined
      ? `${q(f)} is not a table's, ${k.table}`
      : `${q(f)} is not a table's, whose colours are its cells': write \`cell text row 2 RRGGBB\` and \`cell fills row 2 accent1\` on its line, or a cell's by its anchor`;
  if (holder === "chart" && k.kind === "words") return `${q(f)} is not on a chart's own line: ${CHART_INK}`;
  if (FONT_KINDS.includes(k.kind)) return `${q(f)} is set on a line of words, a text box's or a placeholder's: take it off this one`;
  if (holder !== "words" || k.instead === "") return `${q(f)} is nothing a ${holder} has: take it off the line`;
  return `${q(f)} is ${k.on.includes("connector") ? "an arrow" : "a table"}'s: ${k.instead}`;
}

/** Why a fact of a new line of words is not written with it, past the kinds it `takes`; null for one ao works out. */
export function newFactWhy(f: string, takes: readonly string[]): string | null {
  const k = rowOf(f);
  if (k?.measured === true || takes.includes(k?.kind ?? "")) return null;
  if (fillNamed([f]) === "none") return null;
  if (k?.kind === "fill") return `${q(f)} is no fact of a placeholder's new line: save it without, then write it there`;
  if (k?.kind === "outline") return `${q(f)} is set on a piece that stands: save its line without it, then write it there`;
  return whyOf(f, k, "words", false);
}

/** What the facts a line gained ask. */
export interface Asked {
  /** The line with each fact a save does not write there as the folder showed it: what the writers read. */
  readonly now: PieceNode;
  /** The facts ao works out that the line has otherwise than the folder showed. */
  readonly measured: readonly string[];
}

export function factsAsked(
  a: string,
  at: At,
  base: PieceNode,
  now: PieceNode,
  problems: Problem[],
): Asked {
  const typed = now.facts.filter((f) => !base.facts.includes(f));
  const holder = holderOf(base);
  const refused = new Set<string>();
  for (const f of typed) {
    const k = rowOf(f);
    if (k?.measured === true || k?.on?.includes(holder) === true) continue;
    problems.push({ at, why: `{${a}}'s ${whyOf(f, k, holder, base.facts.some((x) => rowOf(x) === k))}` });
    refused.add(f);
  }
  const twice = new Set<string>();
  for (const k of FACTS.filter((x) => x.on !== undefined && now.facts.filter((f) => x.is.test(f)).length > 1)) {
    const all = now.facts.filter((f) => rowOf(f) === k);
    if (all.length < 2 || !all.some((f) => typed.includes(f) && !refused.has(f))) continue;
    problems.push({ at, why: `two \`${k.form ?? k.kind}\` on one line: keep one` });
    twice.add(k.kind);
  }
  const left = now.facts.filter((f) => !refused.has(f) && !twice.has(rowOf(f)?.kind ?? ""));
  const back = base.facts.filter((f) => twice.has(rowOf(f)?.kind ?? "") && !left.includes(f));
  return { now: { ...now, facts: [...left, ...back] }, measured: typed.filter(isMeasured) };
}

/**
 * What a line that asks nothing else is told: colours or a shown fact taken off stay; a fact ao works out typed
 * otherwise is told so where the whole save asks nothing (`alone`). None for a line that only leaves such a fact out.
 */
export function nothingAsked(a: string, at: At, base: PieceNode, now: PieceNode, measured: readonly string[]): Problem[] {
  const [m] = measured;
  const gone = base.facts.find((f) => {
    const k = rowOf(f);
    return k !== null && k.on === undefined && k.measured !== true && !now.facts.includes(f);
  });
  return [
    ...(coloursGone(base, now) ? [coloursStay(at, a, base)] : []),
    ...(gone === undefined ? [] : [{ at, why: `{${a}} keeps its ${q(gone)}: ${rowOf(gone)?.instead ?? ""}` }]),
    ...(m === undefined
      ? []
      : [
          {
            at,
            why: `{${a}}'s ${q(m)} is worked out from the file, not set: change its box, its \`text N pt\` or its words, and its line then shows how they fit`,
            alone: true as const,
          },
        ]),
  ];
}
