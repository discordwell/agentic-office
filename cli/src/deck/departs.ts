// What the folder shows of a piece where it departs from the deck, read from the file's own model beside the
// projection: its runs' language where it is not the deck's, the text size set on the piece itself or on a table's
// cells, a text inset other than the default, a table's cells (cells.ts) and style, a shape that draws nothing, where
// it is drawn when that is near a slide's edge (drawn.ts), and its words' colours and what is behind them where those
// are not the usual ones (behind.ts), and a wordless shape's fill. Each is a fact on the piece's line; `text N pt`, a
// table's `widths` and cell colours, `words X on Y` and `fill X` are written by a save (diff-piece.ts,
// diff-colours.ts, diff-cells.ts), the others are shown only and a save reads them as nothing. A chart's text sizes
// and its series' colours go on its own lines (ao/deck chart-look.ts), which a save writes too (diff-chart-look.ts).
import type { DeckProjection, OpenDocument, PieceView } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";
import {
  drawColor,
  layoutOf,
  masterOf,
  readDeck,
  type ColorContext,
  type DeckModel,
  type PieceModel,
  type TextBody,
} from "@agentic-office/service/core/pml";
import {
  cellFacts,
  chartLookOf,
  runFacts,
  type ChartLook,
  type FolderDeck,
  type FolderPiece,
} from "@agentic-office/service/ao/deck";
import { backsOf, changedBy } from "./backs.ts";
import { q } from "./change.ts";
import { hairOver, hairRoom, noFarther, ontoNothing, oversOf } from "./onto-nothing.ts";
import { emptyBands } from "./bands.ts";
import { colorFacts, nameOf, type BehindCtx, type WordsOn } from "./behind.ts";
import { drawnFacts, inkSeen, slideFit } from "./drawn.ts";
import { loneOf, type Before } from "./lone-words.ts";
import { inkColumns, pixelsOf, type Columns, type MeanColour } from "./ink.ts";
import { jpegMeans } from "./jpeg.ts";
import { langsOf, languagesLine } from "./languages.ts";
import { NO_TITLE, titleless } from "./titleless.ts";

/** The ⚑ kinds of words past their box. */
const OVERFLOWS: ReadonlySet<string> = new Set(["overflows", "may_overflow"]);

export const TEXT_SIZE: RegExp = /^text (\d+(?:\.\d+)?) pt$/u;

/**
 * Why a `text …` fact that is no one size is not written: the range ao shows of words that have several sizes, which
 * a save does not give word by word, or no size; each says to write one, as `example`.
 */
export const noSize = (fact: string, example: string): string =>
  /^text \d+(?:\.\d+)?–\d+(?:\.\d+)? pt$/u.test(fact)
    ? `${q(fact)} is the sizes of words that have several, as ao shows them; a save gives a piece's words one size: write one, as \`${example}\`, or leave the line's sizes as ao shows them`
    : `${q(fact)} is no text size: write one size, as \`${example}\``;
export const WIDTHS: RegExp = /^widths (\d+(?:\.\d+)?(?:, \d+(?:\.\d+)?)*) in$/u;

type Xml = (part: string) => string;

function runsOf(body: TextBody | null): TextBody["paragraphs"][number]["runs"] {
  return body?.paragraphs.flatMap((x) => x.runs) ?? [];
}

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

/** A piece's text: its own body's, or a table's cells'. */
const bodiesOf = (p: PieceModel): (TextBody | null)[] => [
  p.text,
  ...(p.table?.rows.flatMap((r) => r.cells.map((c) => c.text)) ?? []),
];

function textFacts(p: PieceModel): string[] {
  const sizes = [
    ...new Set(
      bodiesOf(p)
        .flatMap(runsOf)
        .flatMap((r) =>
          r.kind === "math" || r.props.size === undefined ? [] : [r.props.size / 100],
        ),
    ),
  ].sort((a, b) => a - b);
  const size =
    sizes.length === 0
      ? []
      : [`text ${sizes.length === 1 ? sizes[0] : `${sizes[0]}–${sizes.at(-1)}`} pt`];
  const ins = p.text?.bodyPr.insets;
  const own =
    ins === undefined
      ? []
      : (["l", "t", "r", "b"] as const).filter(
          (k) => ins[k] !== null && ins[k] !== DEFAULT_INSET[k],
        );
  const inset =
    ins === undefined || own.length === 0
      ? []
      : [
          `inset ${(["l", "t", "r", "b"] as const).map((k) => `${k} ${inch(ins[k] ?? DEFAULT_INSET[k])}`).join(" ")} in`,
        ];
  return [...size, ...inset];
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
function colorsOf(deck: DeckModel, i: number): ColorContext | null {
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

/** An image part's ink by column, read once a deck: a master's picture is drawn behind every slide. */
export function inksOf(doc: OpenDocument): (part: string) => Columns | null {
  const inks = new Map<string, Columns | null>();
  return (part) => {
    if (!inks.has(part)) {
      const b = partBytes(doc, part);
      inks.set(part, b?.ok === true ? inkColumns(b.bytes) : null);
    }
    return inks.get(part) ?? null;
  };
}

/** The projection with each piece's departures added to its facts, and deck.md's lines of the deck's own. */
export interface Departed {
  readonly x: FolderDeck;
  /** The text's languages and where, and the words' usual colours, which lines name only where they differ. */
  readonly deckLines: readonly string[];
  /** Each slide's bands of its content area with no ink, by its anchor (bands.ts). */
  readonly bands: ReadonlyMap<string, string>;
  /** How far past its box each piece's words run onto nothing with no ⚑, by its anchor: ao open keeps it. */
  readonly quiet: ReadonlyMap<string, number>;
}

/** What deck.md's line of the usual colours adds where the pieces that have them are filled with what is behind. */
export const OWN_FILL = ", its own fill";

/**
 * The words' colours most text pieces have, which only the other pieces' lines name; `own`: most of those pieces
 * have what the words are on as a fill of their own, so a new piece gets it only by a fill too.
 */
function usualColors(colors: ReadonlyMap<PieceModel, WordsOn>): { fact: string; own: boolean } | null {
  const counts = new Map<string, { all: number; own: number }>();
  for (const { fact, own } of colors.values()) {
    const n = counts.get(fact) ?? { all: 0, own: 0 };
    counts.set(fact, { all: n.all + 1, own: n.own + (own ? 1 : 0) });
  }
  const [fact, n] = [...counts].sort((a, b) => b[1].all - a[1].all)[0] ?? [];
  return fact === undefined || n === undefined ? null : { fact, own: n.own * 2 > n.all };
}

interface LineCtx {
  readonly xml: Xml;
  /** The file's language, else the one most runs are marked in. */
  readonly deckLang: string | null;
  readonly drawn: ReadonlyMap<PieceModel, readonly string[]>;
  readonly colors: ReadonlyMap<PieceModel, WordsOn>;
  readonly usual: string | null;
  readonly runs: ReadonlyMap<PieceModel, readonly string[]>;
}

/** The facts the folder adds to one piece's line. */
function lineFacts(c: LineCtx, v: PieceView, m: PieceModel, ctx: ColorContext | null): string[] {
  const langs = [...new Set(langsOf(m, c.xml))].sort();
  const lang = langs.some((l) => l !== c.deckLang)
    ? [`language${langs.length > 1 ? "s" : ""} ${langs.join(", ")}`]
    : [];
  const color = c.colors.get(m)?.fact;
  return [
    ...lang,
    ...textFacts(m),
    ...(c.runs.get(m) ?? []),
    ...(color === undefined || color === c.usual ? [] : [color]),
    ...cellFacts(m, v, c.xml, ctx),
    ...fillFact(m, ctx),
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
 * on a line and a line it wrote longer than its siblings (lone-words.ts); null at an open.
 */
export function withDepartures(
  x: DeckProjection,
  bytes: Uint8Array,
  was: Before | null = null,
): Departed {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) return { x, deckLines: [], bands: new Map(), quiet: new Map() };
  const deck = readDeck(opened.doc);
  if (!deck.ok) return { x, deckLines: [], bands: new Map(), quiet: new Map() };
  const texts = new Map(
    packageParts(opened.doc).map((part) => [part.name as string, part.xml?.text ?? ""] as const),
  );
  const xml: Xml = (part) => texts.get(part) ?? "";
  const pairs: Pair[] = [];
  x.slides.forEach((s, i) =>
    paired(s.pieces, deck.model.slides[i]?.pieces ?? [], colorsOf(deck.model, i), pairs),
  );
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
  const colors = new Map(
    fits.flatMap((sf, i) =>
      sf === null ? [] : [...colorFacts(behind, sf, colorsOf(deck.model, i))],
    ),
  );
  const most = usualColors(colors);
  const usual = most?.fact ?? null;
  const views = new Map(pairs.map(([v, m]) => [m, v] as const));
  const lone =
    was === null
      ? new Map<PieceModel, string[]>()
      : loneOf(deck.model, fits, (m) => views.get(m) ?? null, was);
  const c: LineCtx = {
    xml,
    deckLang,
    drawn,
    colors,
    usual,
    runs: new Map(x.slides.flatMap((_, i) => [...runFacts(deck.model, i)])),
  };
  const facts = new Map<PieceView, string[]>();
  const styles = new Map<PieceView, string>();
  const titles = new Map<PieceView, string>();
  const looks = new Map<PieceView, ChartLook>();
  for (const [v, m, ctx] of pairs) {
    if ((m.altTitle ?? "") !== "") titles.set(v, m.altTitle ?? "");
    const look = v.chart === null ? null : chartLookOf(opened.doc, m);
    if (look !== null) looks.set(v, look);
    const style = styleFact(deck.model, m);
    if (style !== null) styles.set(v, style);
    const more = lineFacts(c, v, m, ctx);
    if (more.length > 0) facts.set(v, more);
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
  const models = new Map(pairs.map(([v, m]) => [v, m] as const));
  const seen = inkSeen(deck.model, pairs, ink, drawn);
  // Words past an unseen box onto nothing are no fault a viewer sees: a ⚑ only where a save made the piece so or its
  // words run farther. An overflow within ao's measuring error that a hair's more room holds is none on any piece.
  const asWas = (v: PieceView): boolean => !changedBy(v, was) || noFarther(was?.quiet, v);
  const quiet = (v: PieceView): boolean => {
    const m = models.get(v);
    if (m === undefined) return false;
    return (nothing.has(m) && asWas(v)) || (hair.has(m) && hairOver(v.fit));
  };
  const still = pairs.filter(([v, m]) => nothing.has(m) && asWas(v)).map(([v]) => v);
  const grown = (v: PieceView): FolderPiece => {
    const [title, look, lone] = [titles.get(v), looks.get(v), loneBy.get(v)];
    const m = models.get(v);
    const unseen = m === undefined ? null : (colors.get(m)?.flag ?? null);
    const backs = backsOf(v, was, x.header.places);
    return {
      ...v,
      // Its fit is what the folder prints as the overflow's ⚑ (render.ts): a quiet one prints none.
      ...(quiet(v) ? { fit: null } : {}),
      flags: v.flags.filter((f) => (!quiet(v) || !OVERFLOWS.has(f.flag)) && seen(v, f)),
      facts: [...withStyle(v.facts, styles.get(v)), ...(facts.get(v) ?? [])],
      children: v.children.map(grown),
      ...(title === undefined ? {} : { altTitle: title }),
      ...(look === undefined ? {} : { chartLook: look }),
      ...(lone === undefined ? {} : { loneWords: lone }),
      ...(unseen === null ? {} : { unseen }),
      ...(backs.size === 0 ? {} : { backs }),
    };
  };
  const deckLines = [
    languagesLine(deck.model, xml),
    ...(usual === null
      ? []
      : [
          `A text piece's ${usual.replace(/^words /u, "words are ")}${most?.own === true ? OWN_FILL : ""}, unless its line names other colours.`,
        ]),
  ];
  const bands = new Map(
    fits.flatMap((sf, i) => {
      const [band, anchor] = [sf === null ? null : emptyBands(deck.model, sf), x.slides[i]?.anchor];
      return band === null || anchor === undefined ? [] : [[anchor, band] as const];
    }),
  );
  // A slide's own ⚑ lines and those of words unseen are ao's too, and count among deck.md's ⚑ of its slide.
  const untitled = new Set([...titleless(deck.model)].map((i) => x.slides[i]?.anchor));
  const slides = x.slides.map((s) => ({
    ...s,
    pieces: s.pieces.map(grown),
    ...(untitled.has(s.anchor) ? { slideFlags: [NO_TITLE] } : {}),
    places: x.header.places,
  }));
  const unseen = (ps: readonly FolderPiece[]): number =>
    ps.reduce((n, p) => n + (p.unseen === undefined ? 0 : 1) + unseen(p.children), 0);
  const unseenInk = (ps: readonly PieceView[]): number =>
    ps.reduce((n, p) => n + p.flags.filter((f) => !seen(p, f)).length + unseenInk(p.children), 0);
  const more = new Map(
    x.slides.map(
      (s, i) =>
        [
          s.anchor,
          (untitled.has(s.anchor) ? 1 : 0) + unseen(slides[i]?.pieces ?? []) - unseenInk(s.pieces),
        ] as const,
    ),
  );
  const lines = x.lines.map((l) => ({ ...l, flags: l.flags + (more.get(l.anchor) ?? 0) }));
  return { x: { ...x, slides, lines }, deckLines, bands, quiet: oversOf(still) };
}

/** An image part, a PNG or a JPEG, read once a deck for its mean colours: a master's picture is behind every slide. */
function pixelsIn(doc: OpenDocument): (part: string) => MeanColour | null {
  const seen = new Map<string, MeanColour | null>();
  return (part) => {
    if (!seen.has(part)) {
      const b = partBytes(doc, part);
      seen.set(part, b?.ok === true ? (pixelsOf(b.bytes) ?? jpegMeans(b.bytes)) : null);
    }
    return seen.get(part) ?? null;
  };
}
