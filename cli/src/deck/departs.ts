// What the folder shows of a piece where it departs from the deck, read from the file's own model beside the
// projection: its runs' language where it is not the deck's, its text size where its words state one (text-size.ts), a
// text inset other than the default, a table's cells (cells.ts) and style, a shape that draws nothing, where
// it is drawn when that is near a slide's edge (drawn.ts), and its words' colours and what is behind them where those
// are not the usual ones (behind.ts), and a wordless shape's fill. Each is a fact on the piece's line; `text N pt`, a
// table's `widths` and cell colours, `words X on Y` and `fill X` are written by a save (diff-piece.ts,
// diff-colours.ts, diff-cells.ts), the others are shown only and a save reads them as nothing. A chart's text sizes
// and its series' colours go on its own lines (ao/deck chart-look.ts), which a save writes too (diff-chart-look.ts).
import type { DeckProjection, PieceView } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage, packageParts } from "@agentic-office/service/core";
import {
  drawColor,
  layoutOf,
  masterOf,
  readDeck,
  type ColorContext,
  type DeckModel,
  type PieceModel,
} from "@agentic-office/service/core/pml";
import {
  anchoredFacts,
  cellFacts,
  chartLookOf,
  chartTable,
  isLong,
  linesFact,
  outlineFact,
  runFacts,
  type ChartLook,
  type ChartTable,
  type FolderDeck,
  type FolderPiece,
} from "@agentic-office/service/ao/deck";
import { arrowsShown } from "./arrows.ts";
import { backsOf, type OnFlag } from "./backs.ts";
import { q } from "./change.ts";
import { asAtOpen, hairOver, hairRoom, lettersInside, ontoNothing, overNow, pastFact, type OversAtOpen } from "./onto-nothing.ts";
import { filledOf } from "./bands.ts";
import { coloursSuited } from "./colour-suits.ts";
import { heldToAdded, statedFor } from "./deck-way.ts";
import { colorFacts, groundsOf, nameOf, type BehindCtx, type WordsOn } from "./behind.ts";
import { drawnFacts, inkSeen, slideFit, type DrawnDeck } from "./drawn.ts";
import { faintCells } from "./faint-cells.ts";
import { faintMarks } from "./faint-marks.ts";
import { faintOn, type Faint } from "./faint.ts";
import { brokenIn } from "./broken-words.ts";
import { groundSaid } from "./ground.ts";
import { loneOf, type Before } from "./lone-words.ts";
import type { LaidWith } from "./folder.ts";
import { groundsShown } from "./grounds-shown.ts";
import { facesLine } from "./own-faces.ts";
import { inksOf, pixelsIn } from "./image-parts.ts";
import { langsOf, languagesLine } from "./languages.ts";
import { masterFacts, NO_MASTERS } from "./master-facts.ts";
import { sizeFacts } from "./text-size.ts";
import { titleEvens } from "./title-even.ts";
import { NO_TITLE, titleless } from "./titleless.ts";
import { oneFigures } from "./one-figure.ts";
import { sizesGiven } from "./own-looks.ts";
import { paraFacts } from "./para-looks.ts";
import { unprintedMarks } from "./unprinted.ts";
import { signsOf, type Signs } from "./untouched.ts";
import { shownBeside, usualBack, usualLine, usualOf, type Usual, type UsualBack } from "./usual-colours.ts";

/** The ⚑ kinds of words past their box. */
const OVERFLOWS: ReadonlySet<string> = new Set(["overflows", "may_overflow"]);

export const WIDTHS: RegExp = /^widths (\d+(?:\.\d+)?(?:, \d+(?:\.\d+)?)*) in$/u;

type Xml = (part: string) => string;

/** A table's style by its name in the file, set beside its header-row mark: what marking the header draws. */
function styleFact(deck: DeckModel, p: PieceModel): string | null {
  if (p.table === null) return null;
  const id = p.table.style;
  if (id === null) return "no table style";
  const name = deck.tableStyles.styles.get(id.toUpperCase())?.name ?? "";
  return name === "" ? `table style ${id}` : `table style "${name}"`;
}

const inch = (emu: number): string => (emu / 914_400).toFixed(2);
const DEFAULT_INSET = { l: 91_440, r: 91_440, t: 45_720, b: 45_720 } as const;

function insetFact(p: PieceModel): string[] {
  const ins = p.text?.bodyPr.insets;
  const own =
    ins === undefined
      ? []
      : (["l", "t", "r", "b"] as const).filter(
          (k) => ins[k] !== null && ins[k] !== DEFAULT_INSET[k],
        );
  if (ins === undefined || own.length === 0) return [];
  const sides = (["l", "t", "r", "b"] as const).map((k) => `${k} ${inch(ins[k] ?? DEFAULT_INSET[k])}`);
  return [sides.every((s) => s.endsWith(" 0.00")) ? "inset 0 in" : `inset ${sides.join(" ")} in`];
}

/** A shape a reader sees nothing of, though a screen reader reads it: no words, no fill and no outline. */
function drawsNothing(p: PieceModel, xml: Xml): string[] {
  if (p.placeholder !== null || (p.kind !== "shape" && p.kind !== "text")) return [];
  const filled = p.fill !== "none" && (p.fill !== "inherited" || (p.style?.fill ?? null) !== null);
  if (hasWords(p) || filled) return [];
  const el = xml(p.src.part).slice(p.src.from, p.src.to);
  const ln = /<(?:\w+:)?ln\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?ln>)/u.exec(el);
  const lnRef = /<(?:\w+:)?lnRef idx="(\d+)"/u.exec(el)?.[1] ?? "0";
  const line =
    ln === null || !/Fill\b/u.test(ln[1] ?? "")
      ? lnRef !== "0"
      : !/<(?:\w+:)?noFill\b/u.test(ln[1] ?? "");
  return line ? [] : ["draws nothing (no words, fill or outline)"];
}

const hasWords = (p: PieceModel): boolean =>
  p.text?.paragraphs.some((x) => x.runs.some((r) => r.kind === "text" && r.text.trim() !== "")) ===
  true;

/**
 * A shape with no words and a solid fill: `fill accent1` where it is a theme colour as is, which follows the theme,
 * else `fill RRGGBB` as drawn; a save sets either when it changes.
 */
function fillFact(p: PieceModel, ctx: ColorContext | null): string[] {
  if (ctx === null || (p.kind !== "shape" && p.kind !== "text") || hasWords(p)) return [];
  const fill = p.fill === "inherited" ? (p.style?.fill ?? null) : p.fill;
  if (fill === null || typeof fill === "string") return [];
  return [`fill ${nameOf(fill) ?? drawColor(fill, ctx).rgb}`];
}

/** The view's pieces paired with the model's, by their shape id in order. */
function paired(
  views: readonly PieceView[],
  models: readonly PieceModel[],
  ctx: ColorContext | null,
  out: Pair[],
): void {
  const left = [...models];
  for (const v of views) {
    const k = left.findIndex((m) => m.fileId === v.file.id);
    const m = left[k];
    if (m === undefined) continue;
    left.splice(k, 1);
    out.push([v, m, ctx]);
    paired(v.children, m.children, ctx, out);
  }
}

type Pair = [PieceView, PieceModel, ColorContext | null];

/** The colours slide i draws with: its master's theme, through its colour map. */
export function colorsOf(deck: DeckModel, i: number): ColorContext | null {
  const slide = deck.slides[i];
  const master = slide === undefined ? null : masterOf(deck, slide);
  if (slide === undefined || master === null) return null;
  const map = slide.clrMapOvr ?? layoutOf(deck, slide)?.clrMapOvr ?? master.clrMap;
  return { theme: master.theme.colors, map };
}

/** Each piece of the file's model with the view the folder lays it out from. */
export function viewsOf(x: DeckProjection, deck: DeckModel): Map<PieceModel, PieceView> {
  const pairs: Pair[] = [];
  x.slides.forEach((s, i) => paired(s.pieces, deck.slides[i]?.pieces ?? [], null, pairs));
  return new Map(pairs.map(([v, m]) => [m, v] as const));
}

/** The projection with each piece's departures added to its facts, and deck.md's lines of the deck's own. */
export interface Departed extends Omit<LaidWith, "quiet" | "advised"> {
  readonly x: FolderDeck;
  /** How far past its box the words of each piece that overflows run, by its anchor: ao open keeps it. */
  readonly overs: OversAtOpen;
  /** The sizes its layout gives a piece's words, by its anchor (own-looks.ts). */
  readonly sizes: ReadonlyMap<string, readonly number[]>;
  /** The alignment and spacing its layout gives them (para-looks.ts). */
  readonly paras: ReadonlyMap<string, readonly string[]>;
  /** What the file holds of each piece, as a sign by its anchor (untouched.ts). */
  readonly signs: Signs;
  /** The words that are hard to read by their colour (faint.ts). */
  readonly faint: readonly Faint[];
  readonly added: OnFlag;
  /** The slides as they are drawn; none of a file whose model does not read. */
  readonly drawn?: DrawnDeck;
}

/** The projection alone, of a file whose model does not read. */
const bare = (x: DeckProjection): Departed => ({
  x,
  parts: new Map(),
  deckLines: [],
  bands: new Map(),
  overs: new Map(),
  sizes: new Map(),
  paras: new Map(),
  usualBacks: new Map(),
  grounds: {},
  filled: null,
  unprinted: new Map(),
  masters: NO_MASTERS,
  signs: new Map(),
  faint: [],
  added: () => false,
});

interface LineCtx {
  readonly xml: Xml;
  /** The file's language, else the one most runs are marked in. */
  readonly deckLang: string | null;
  readonly drawn: ReadonlyMap<PieceModel, readonly string[]>;
  readonly colors: ReadonlyMap<PieceModel, WordsOn>;
  readonly usual: Usual | null;
  readonly runs: ReadonlyMap<PieceModel, readonly string[]>;
  readonly sizes: ReadonlyMap<PieceModel, string>;
  readonly paras: ReadonlyMap<PieceModel, readonly string[]>;
  readonly anchored: ReadonlyMap<PieceModel, string>;
}

/** The facts the folder adds to one piece's line. */
function lineFacts(c: LineCtx, v: PieceView, m: PieceModel, ctx: ColorContext | null): string[] {
  const langs = [...new Set(langsOf(m, c.xml))].sort();
  const lang = langs.some((l) => l !== c.deckLang)
    ? [`language${langs.length > 1 ? "s" : ""} ${langs.join(", ")}`]
    : [];
  const words = c.colors.get(m);
  const color = words === undefined ? null : shownBeside(c.usual, words);
  const size = c.sizes.get(m);
  const anchored = c.anchored.get(m);
  return [
    ...lang,
    ...(size === undefined ? [] : [size]),
    ...(c.paras.get(m) ?? []),
    ...(anchored === undefined ? [] : [anchored]),
    ...insetFact(m),
    ...(c.runs.get(m) ?? []),
    ...(color === null ? [] : [color]),
    ...cellFacts(m, v, c.xml, ctx),
    ...linesFact(m, c.xml, ctx),
    ...fillFact(m, ctx),
    ...outlineFact(m, c.xml, ctx),
    ...drawsNothing(m, c.xml),
    ...(c.drawn.get(m) ?? []),
  ];
}

/** A piece's facts with its table style set right after its header-row mark. */
function withStyle(facts: readonly string[], style: string | undefined): string[] {
  if (style === undefined) return [...facts];
  const at = facts.indexOf("no header row marked");
  return at < 0 ? [style, ...facts] : [...facts.slice(0, at + 1), style, ...facts.slice(at + 1)];
}

/**
 * `was`: at a save, each piece's width and words before it, so a box it made or narrowed names the words it leaves alone
 * on a line and a line it wrote longer than its siblings (lone-words.ts); null at an open. `flagged`: at an open of a
 * folder that is there, the pieces its files have an overflow's ⚑ on, which a save made.
 */
export function withDepartures(
  x: DeckProjection,
  bytes: Uint8Array,
  was: Before | null = null,
  flagged: ReadonlySet<string> = new Set(),
): Departed {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) return bare(x);
  const deck = readDeck(opened.doc);
  if (!deck.ok) return bare(x);
  const texts = new Map(
    packageParts(opened.doc).map((part) => [part.name as string, part.xml?.text ?? ""] as const),
  );
  const xml: Xml = (part) => texts.get(part) ?? "";
  const bySlide = x.slides.map((s, i) => {
    const out: Pair[] = [];
    paired(s.pieces, deck.model.slides[i]?.pieces ?? [], colorsOf(deck.model, i), out);
    return out;
  });
  const pairs = bySlide.flat();
  const all = pairs.flatMap(([, m]) => langsOf(m, xml));
  const counts = new Map<string, number>();
  for (const l of all) counts.set(l, (counts.get(l) ?? 0) + 1);
  const named = x.header.properties?.language ?? "";
  const deckLang = named !== "" ? named : ([...counts].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null);
  const ink = inksOf(opened.doc);
  const anchors = new Map(pairs.map(([v, m]) => [m, v.anchor] as const));
  const anchorOf = (m: PieceModel): string | null => anchors.get(m) ?? null;
  const fits = x.slides.map((_, i) => slideFit(deck.model, i));
  const pixels = pixelsIn(opened.doc);
  const drawn = new Map(
    fits.flatMap((sf) =>
      sf === null ? [] : [...drawnFacts(deck.model, sf, ink, pixels, anchorOf)],
    ),
  );
  const behind: BehindCtx = { deck: deck.model, doc: opened.doc, xml, pixels };
  const views = new Map(pairs.map(([v, m]) => [m, v] as const));
  const inked = fits.map((sf, i) => {
    const theme = colorsOf(deck.model, i);
    if (sf === null || theme === null) return { colors: [], faint: [] };
    const grounds = groundsOf(behind, sf, theme);
    const at = [deck.model, x.slides[i]?.number ?? i + 1, sf, theme] as const;
    const viewOf = (m: PieceModel): PieceView | undefined => views.get(m);
    return {
      colors: [...colorFacts(behind, sf, theme, grounds)],
      faint: [...faintOn(...at, grounds, viewOf), ...faintMarks(...at, grounds, viewOf), ...faintCells(behind, at[1], sf, theme, viewOf)],
    };
  });
  const colors = new Map(inked.flatMap((s) => s.colors));
  const faint = inked.flatMap((s) => s.faint);
  const most = usualOf(colors);
  const usual = most?.colours.fact ?? null;
  const lone = loneOf(deck.model, fits, (m) => views.get(m) ?? null, was);
  const paras = paraFacts(deck.model, fits, anchorOf);
  const c: LineCtx = {
    xml,
    deckLang,
    drawn,
    colors,
    usual: most,
    runs: new Map(x.slides.flatMap((_, i) => [...runFacts(deck.model, i)])),
    sizes: new Map(x.slides.flatMap((_, i) => [...sizeFacts(deck.model, i)])),
    paras: paras.own,
    anchored: new Map(deck.model.slides.flatMap((s) => [...anchoredFacts(deck.model, s)])),
  };
  const arrows = new Map(deck.model.slides.flatMap((s) => [...arrowsShown(s, anchorOf)]));
  const evens = titleEvens(deck.model, fits);
  const facts = new Map<PieceView, string[]>();
  const usualBacks = new Map<string, UsualBack>();
  const styles = new Map<PieceView, string>();
  const titles = new Map<PieceView, string>();
  const looks = new Map<PieceView, ChartLook>();
  const tables = new Map<PieceView, ChartTable>();
  for (const [v, m, ctx] of pairs) {
    if ((m.altTitle ?? "") !== "") titles.set(v, m.altTitle ?? "");
    const look = v.chart === null ? null : chartLookOf(opened.doc, m);
    if (look !== null) looks.set(v, look);
    const table = v.chart === null ? null : chartTable(opened.doc, m);
    if (table !== null && isLong(table)) tables.set(v, table);
    const style = styleFact(deck.model, m);
    if (style !== null) styles.set(v, style);
    const even = evens.get(m);
    const more = [...(arrows.get(m)?.facts ?? []), ...lineFacts(c, v, m, ctx), ...(even === undefined ? [] : [even])];
    if (more.length > 0) facts.set(v, more);
    const words = colors.get(m);
    const back =
      most === null || ctx === null || words === undefined || words.fact === usual
        ? null
        : usualBack(most, words, ctx);
    if (back !== null) usualBacks.set(v.anchor, back);
  }
  const loneBy = new Map(
    pairs.flatMap(([v, m]) => (lone.has(m) ? [[v, lone.get(m)] as const] : [])),
  );
  // The alt title, a chart's look, words left alone or unseen and the departures a deleted line puts back are ao's:
  // the projection the typed tools read has no field for them, a FolderPiece has (render.ts).
  const nothing = new Set(
    fits.flatMap((sf) => (sf === null ? [] : [...ontoNothing(deck.model, sf)])),
  );
  const hair = new Set(fits.flatMap((sf) => (sf === null ? [] : [...hairRoom(deck.model, sf)])));
  const inside = new Set(fits.flatMap((sf) => (sf === null ? [] : [...lettersInside(sf)])));
  const models = new Map(pairs.map(([v, m]) => [v, m] as const));
  const seen = inkSeen(deck.model, pairs, ink, drawn);
  const stated = statedFor(deck.model, models);
  // Words past an unseen box onto nothing are no fault a viewer sees: a ⚑ only where a save since ao open made them
  // run so far. An overflow within ao's measuring error that a hair's more room holds is none on any piece.
  const own = (v: PieceView): boolean => was === null ? !flagged.has(v.anchor) : asAtOpen(was.overs, v);
  const still = new Set(pairs.filter(([v, m]) => nothing.has(m) && own(v)).map(([v]) => v));
  const over = pairs.map(([v]) => v).filter((v) => still.has(v) || OVERFLOWS.has(v.fit?.status ?? ""));
  const quiet = (v: PieceView): boolean => {
    const m = models.get(v);
    return still.has(v) || (m !== undefined && ((hair.has(m) && hairOver(v.fit)) || (inside.has(m) && OVERFLOWS.has(v.fit?.status ?? ""))));
  };
  const grown = (v: PieceView): FolderPiece => {
    const [title, look, table, lone] = [titles.get(v), looks.get(v), tables.get(v), loneBy.get(v)];
    const m = models.get(v);
    const unseen = m === undefined ? null : (colors.get(m)?.flag ?? null);
    const backs = backsOf(v, was, x.header.places, stated);
    const past = still.has(v) ? pastFact(v.fit) : null;
    const arrow = m === undefined ? undefined : arrows.get(m);
    const suited = coloursSuited(v, m === undefined ? undefined : colors.get(m));
    return {
      ...v,
      units: suited.units,
      ...(arrow?.label == null ? {} : { label: arrow.label }),
      // Its fit is what the folder prints as the overflow's ⚑ (render.ts): a quiet one prints none, its line how far.
      // Words drawn broken do not fit, however little height they take.
      ...(quiet(v) || (v.fit?.status === "fits" && lone?.some((l) => brokenIn(l) !== null) === true) ? { fit: null } : {}),
      flags: suited.flags.filter((f) => (!quiet(v) || !OVERFLOWS.has(f.flag)) && seen(v, f)),
      facts: [
        ...(past === null ? [] : [past]),
        // A connector's turn is part of how it goes from end to end.
        ...withStyle(v.facts, styles.get(v)).filter((f) => arrow?.label == null || !/^turned /u.test(f)),
        ...(facts.get(v) ?? []),
      ],
      children: v.children.map(grown),
      ...(title === undefined ? {} : { altTitle: title }),
      ...(look === undefined ? {} : { chartLook: look }),
      ...(table === undefined ? {} : { chartTable: table }),
      ...(lone === undefined ? {} : { loneWords: lone }),
      ...(unseen === null ? {} : { unseen }),
      ...(instead.has(v) ? { instead: instead.get(v) ?? "" } : {}),
      ...(backs.size === 0 ? {} : { backs }),
    };
  };
  const instead = oneFigures(deck.model, (m) => views.get(m) ?? null);
  const deckLines = [languagesLine(deck.model, xml), ...facesLine(deck.model), ...(most === null ? [] : [usualLine(most)])];
  const bands = new Map(
    fits.flatMap((sf, i) => {
      const [band, anchor] = [sf === null ? null : filledOf(deck.model, sf), x.slides[i]?.anchor];
      return band === null || anchor === undefined ? [] : [[anchor, band] as const];
    }),
  );
  // A slide's own ⚑ lines are ao's too.
  const untitled = new Set([...titleless(deck.model)].map((i) => x.slides[i]?.anchor));
  const slides = x.slides.map((s, i) => ({
    ...s,
    pieces: s.pieces.map(grown),
    ...(untitled.has(s.anchor) ? { slideFlags: [NO_TITLE] } : {}),
    background: groundSaid(behind, deck.model.slides[i], colorsOf(deck.model, i)),
    places: x.header.places,
  }));
  const overs = new Map(over.map((v) => [v.anchor, overNow(v, still.has(v))] as const));
  const masters = masterFacts(deck.model, { fits, anchorOf, doc: opened.doc });
  const signs = signsOf(deck.model, bySlide.map((ps) => ps.map(([v, m]) => [v, m] as const)), xml);
  const sizes = sizesGiven(deck.model, fits, anchorOf);
  const unprinted = unprintedMarks(deck.model, x.slides);
  return {
    x: { ...x, slides },
    parts: new Map(x.slides.map((s, i) => [s.anchor, deck.model.slides[i]?.part.split("/").at(-1) ?? ""] as const)),
    deckLines,
    bands,
    overs,
    sizes,
    paras: paras.given,
    usualBacks,
    filled: pairs.flatMap(([v, m]) => (colors.get(m)?.own === true ? [v.anchor] : [])),
    grounds: groundsShown(behind, pairs.map(([v, m]) => [v.placeholder, colors.get(m)] as const)),
    unprinted,
    masters,
    signs,
    faint,
    added: heldToAdded(deck.model, anchors, was),
    drawn: { deck: deck.model, doc: opened.doc, fits, ink, anchorOf },
  };
}
