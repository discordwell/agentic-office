// The deck as its file has it, for a program that reads and changes its lines (`agentic-office/calls`): each piece's line
// with what the file itself sets, and nothing measured with fonts, sampled from pictures, held to the deck's ways or
// advised. So a line says the same whatever stands beside it on its slide or in the deck: `words X` where the piece sets
// a colour, `on Y` where it has a fill, and not where others differ from it.
import type { DeckProjection, OpenDocument, PieceView, SlideView } from "@agentic-office/contracts";
import {
  anchoredFacts,
  cellFacts,
  chartLookOf,
  chartView,
  linesFact,
  outlineFact,
  runFacts,
  type FolderPiece,
  type FolderSlide,
} from "@agentic-office/service/ao/deck";
import { DEFAULT_LIMITS, openPackage, packagePart } from "@agentic-office/service/core";
import { readDeck, type ColorContext, type DeckModel, type PieceModel, type SlideModel } from "@agentic-office/service/core/pml";
import { arrowsShown } from "./arrows.ts";
import { ownColours } from "./behind.ts";
import { bare, colorsOf, fillFact, insetFact, paired, styleFact, withStyle, type Departed, type Pair } from "./departs.ts";
import { isMeasured } from "./facts.ts";
import { groundSaid } from "./ground.ts";
import { masterFacts } from "./master-facts.ts";
import { langsOf } from "./languages.ts";
import { sizesGiven } from "./own-looks.ts";
import { paraFacts, paraLooks } from "./para-looks.ts";
import { sizeFacts } from "./text-size.ts";
import { unprintedMarks } from "./unprinted.ts";

/** Each piece with its path among its slide's, members after their group. */
const withPaths = (ps: readonly PieceModel[], base: readonly number[] = []): (readonly [PieceModel, readonly number[]])[] =>
  ps.flatMap((p, i) => [[p, [...base, i]] as const, ...withPaths(p.children, [...base, i])]);

/** What a deck's lines are read from. */
export interface Filed {
  readonly doc: OpenDocument;
  readonly deck: DeckModel;
  /** Each piece by the anchor its line has. */
  readonly pieces: ReadonlyMap<string, PieceModel>;
}

/** What each piece's layout gives it, by its anchor, which its line does not say (own-looks.ts). */
export function givenBy({ deck, pieces }: Filed): { readonly sizes: ReadonlyMap<string, readonly number[]>; readonly paras: ReadonlyMap<string, readonly string[]> } {
  const names = new Map([...pieces].map(([a, m]) => [m, a] as const));
  const all = deck.slides.map((slide) => ({ slide, all: withPaths(slide.pieces) }));
  const anchorOf = (m: PieceModel): string | null => names.get(m) ?? null;
  return { sizes: sizesGiven(deck, all, anchorOf), paras: paraFacts(deck, all, anchorOf).given };
}

/** What a slide's lines are read from beside its view. */
export interface FiledDeck {
  readonly doc: OpenDocument;
  readonly deck: DeckModel;
  /** The language its properties name; "" for none. */
  readonly lang: string;
}
export interface FiledSlide {
  readonly slide: FolderSlide;
  /** Each piece by the anchor its line has. */
  readonly pieces: ReadonlyMap<string, PieceModel>;
  /** The pieces whose own fill their words stand on. */
  readonly filled: readonly string[];
}

/** What was made of a slide's view, with what beside it that was made of. */
const FILED = new WeakMap<SlideView, { readonly lang: string; readonly masters: DeckModel["masters"]; readonly made: FiledSlide }>();

/** One slide's lines as the file has them, from its view alone. */
export function filedSlide({ doc, deck, lang }: FiledDeck, s: SlideView, slide: SlideModel): FiledSlide {
  // A slide's view is one object for as long as it, what it is drawn on and its names stay (core/pieces views.ts).
  const kept = FILED.get(s);
  if (kept !== undefined && kept.lang === lang && kept.masters.length === deck.masters.length && kept.masters.every((m, k) => m === deck.masters[k])) return kept.made;
  const i = s.number - 1;
  const xml = (part: string): string => packagePart(doc, part)?.xml?.text ?? "";
  const pieces = new Map<string, PieceModel>();
  const filled: string[] = [];
  const theme = colorsOf(deck, i);
  const pairs: Pair[] = [];
  paired(s.pieces, slide.pieces, theme, pairs);
  for (const [v, m] of pairs) pieces.set(v.anchor, m);
  const models = new Map(pairs.map(([v, m]) => [v, m] as const));
  const anchors = new Map(pairs.map(([v, m]) => [m, v.anchor] as const));
  const paths = new Map(withPaths(slide.pieces));
  const [runs, sizes, anchored] = [runFacts(deck, i, true), sizeFacts(deck, i), anchoredFacts(deck, slide)];
  const arrows = arrowsShown(slide, (m) => anchors.get(m) ?? null);
  const factsOf = (v: PieceView, m: PieceModel, ctx: ColorContext | null): string[] => {
    const path = paths.get(m) ?? [];
    const langs = [...new Set(langsOf(m, xml))].sort();
    const colours = ctx === null ? null : ownColours({ deck, doc, xml, pixels: () => null }, slide, path, m, ctx);
    if (colours?.filled === true) filled.push(v.anchor);
    return [
      ...(arrows.get(m)?.facts ?? []),
      ...(lang !== "" && langs.some((l) => l !== lang) ? [`language${langs.length > 1 ? "s" : ""} ${langs.join(", ")}`] : []),
      ...(sizes.get(m) === undefined ? [] : [sizes.get(m) ?? ""]),
      ...paraLooks(deck, slide, path, m).own,
      ...(anchored.get(m) === undefined ? [] : [anchored.get(m) ?? ""]),
      ...insetFact(m),
      ...(runs.get(m) ?? []),
      ...(colours?.fact == null ? [] : [colours.fact]),
      ...cellFacts(m, v, xml, ctx),
      ...linesFact(m, xml, ctx),
      ...fillFact(m, ctx),
      ...outlineFact(m, xml, ctx),
    ];
  };
  const ctxOf = new Map(pairs.map(([v, , ctx]) => [v, ctx] as const));
  const filed = (v: PieceView): FolderPiece => {
    const m = models.get(v);
    if (m === undefined) return { ...v, fit: null, flags: [], children: v.children.map(filed) };
    const arrow = arrows.get(m)?.label ?? null;
    const look = v.chart === null ? null : chartLookOf(doc, m, Number.POSITIVE_INFINITY);
    const facts = withStyle(v.facts, styleFact(deck, m) ?? undefined);
    return {
      ...v,
      ...(arrow === null ? {} : { label: arrow }),
      fit: null,
      flags: [],
      units: v.units.map((u) => ({ ...u, paragraphs: u.paragraphs.map((p) => ({ ...p, flags: [] })) })),
      // A connector's turn is part of how it goes from end to end.
      facts: [...facts.filter((f) => arrow === null || !/^turned /u.test(f)), ...factsOf(v, m, ctxOf.get(v) ?? null)].filter((f) => !isMeasured(f)),
      children: v.children.map(filed),
      ...((m.altTitle ?? "") === "" ? {} : { altTitle: m.altTitle ?? "" }),
      ...(look === null ? {} : { chartLook: look }),
      ...(v.chart === null ? {} : { chart: chartView(doc, m, true) }),
    };
  };
  const made: FiledSlide = {
    slide: {
      ...s,
      pieces: s.pieces.map(filed),
      notes: { ...s.notes, paragraphs: s.notes.paragraphs.map((p) => ({ ...p, flags: [] })) },
      background: groundSaid({ deck, doc, xml }, slide, theme),
    },
    pieces,
    filled,
  };
  FILED.set(s, { lang, masters: deck.masters, made });
  return made;
}

/** The deck's lines as its file has them; null for a file whose model does not read. */
export function asFiled(x: DeckProjection, bytes: Uint8Array): { readonly laid: Departed; readonly filed: Filed } | null {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || read?.ok !== true) return null;
  const [doc, deck] = [opened.doc, read.model];
  const lang = x.header.properties?.language ?? "";
  const made = x.slides.map((s, i): FiledSlide => {
    const slide = deck.slides[i];
    return slide === undefined ? { slide: s, pieces: new Map(), filled: [] } : filedSlide({ doc, deck, lang }, s, slide);
  });
  const slides = made.map((m) => m.slide);
  const laid = {
    ...bare({ ...x, slides }),
    masters: masterFacts(deck, { fits: deck.slides.map(() => null), anchorOf: () => null, doc }),
    parts: new Map(x.slides.map((s, i) => [s.anchor, deck.slides[i]?.part.split("/").at(-1) ?? ""] as const)),
    filled: made.flatMap((m) => m.filled),
    unprinted: unprintedMarks(deck, x.slides),
  };
  return { laid, filed: { doc, deck, pieces: new Map(made.flatMap((m) => [...m.pieces])) } };
}
