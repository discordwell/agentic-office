// What is wrong with how the boxes of one slide stand on it: words that need more room than their box or their panel has, a
// box over the words of another, and what lies off the slide. It is ao open's own measure, in its ⚑ lines' words, less what no
// viewer minds: what runs onto nothing, and pieces that stand on one another as they were meant to, which the check
// passes over too (found/deck-meant.ts, found/deck-set-on.ts).
import type { DeckFlag, FitFact, OpenDocument, PieceView } from "@agentic-office/contracts";
import { flagOn, piecesByAnchor, type FolderSlide } from "@agentic-office/service/ao/deck";
import { packagePart } from "@agentic-office/service/core";
import { contrast } from "@agentic-office/service/core/checks";
import { bodyWords } from "@agentic-office/service/ao/check";
import { frameOf, intersect, layoutBody, packMetrics, type BodyFit, type PieceExtent } from "@agentic-office/service/core/fit";
import { bodyWays, geometryKey, slideGeometry, type PieceGeometry } from "@agentic-office/service/core/pieces";
import { coverOf, type DeckModel, type PieceModel } from "@agentic-office/service/core/pml";
import type { AnchorId, Box, Emu } from "@agentic-office/types";
import { groundsOf } from "./behind.ts";
import { colorsOf } from "./departs.ts";
import { inkSeen, pastBand, slideFit, type DrawnDeck, type Placed, type SlideFit } from "./drawn.ts";
import { inksOf } from "./faint.ts";
import { fadesOut } from "./found/deck-faded.ts";
import { runsPerhaps } from "./found/deck-lands.ts";
import { pairMeant } from "./found/deck-meant.ts";
import { onPurpose } from "./found/deck-set-on.ts";
import { leaves, slideOf, type Piece, type Slide } from "./found/drawn-slide.ts";
import { pixelsIn } from "./image-parts.ts";
import type { Columns } from "./ink.ts";
import { inkOf, ontoNothing, withinError, wordsIn } from "./onto-nothing.ts";

type Flag<F extends DeckFlag["flag"]> = Extract<DeckFlag, { readonly flag: F }>;
type Edge = Flag<"off_slide">["side"];

/** One of them, on the piece with this anchor; `said`: the words of its ⚑ line, or of the fact on its own. Lengths are in EMU. */
export type Misfit = { readonly anchor: string; readonly said: string } & (
  /** `across`: they are widths, of words that do not break into lines. */
  | { readonly kind: "over"; readonly by: number; readonly needs: number; readonly across: boolean }
  /** `other`: the piece behind it. */
  | { readonly kind: "covers"; readonly other: string; readonly w: number; readonly h: number }
  | { readonly kind: "outside"; readonly side: Edge; readonly by: number; readonly wholly: boolean }
);
type Of<K extends Misfit["kind"]> = Extract<Misfit, { readonly kind: K }>;

export interface MeasuredDeck {
  readonly doc: OpenDocument;
  readonly deck: DeckModel;
  /** An image part's ink by column (image-parts.ts). */
  readonly ink: (part: string) => Columns | null;
}

/** A slide's own lines and each one's piece in the model, by its anchor. */
interface FiledPieces {
  readonly slide: FolderSlide;
  readonly pieces: ReadonlyMap<string, PieceModel>;
}

/** An overrun under this, 0.12 in, shows in no slide, but where it is half a line of small print. */
const SEEN = 109_728;
/** Letters past an edge by less than this, 0.03 in, are not seen to be. */
const HAIR = 27_432;
/** What a face that is not at hand takes at the least of its stand-in's widths, and of the height of its lines. */
const [NARROWER, LOWER] = [0.85, 0.9];
/** Words in less contrast than this to what is behind them, such as a chapter's number set large and pale, are none to read. */
const GHOST = 2;
/** A fill that covers no more than this lets the words behind it be read, as a highlighter does. */
const SHEER = 0.5;

const inch = (emu: number): string => (emu / 914_400).toFixed(2);
const shows = (by: number, e: PieceExtent | undefined): boolean => by >= SEEN || (e !== undefined && e.words.length > 0 && by >= Math.min(...e.words.map((l) => l.h)) / 2);
const about = (said: string): string => said.replace(/ by ([\d.]+) in \(needs ([\d.]+) in\)/u, " by about $1 in (needs about $2 in, measured with a font of other widths)");

/** Slide `i` of the deck, from 0, and what is wrong with its boxes, in their drawing order. */
export function misfits(measured: MeasuredDeck, i: number, filed: FiledPieces): Misfit[] {
  const sf = slideFit(measured.deck, i);
  if (sf === null) return [];
  const slide = new Measured(measured, i, sf, filed);
  return slide.anchors.flatMap((anchor) => slide.wrongWith(anchor));
}

class Measured {
  readonly anchors: readonly string[];
  readonly #d: DrawnDeck;
  readonly #s: Slide;
  readonly #at: ReadonlyMap<string, Placed>;
  readonly #views: ReadonlyMap<string, PieceView>;
  readonly #geometry: ReadonlyMap<string, PieceGeometry>;
  readonly #inkSeen: ReturnType<typeof inkSeen>;
  /** What each piece's words run over, once asked. */
  readonly #overs = new Map<string, Of<"over"> | null>();
  #quiet: ((p: PieceModel, fit: FitFact | null) => boolean) | undefined;

  constructor({ doc, deck, ink }: MeasuredDeck, i: number, sf: SlideFit, filed: FiledPieces) {
    const names = new Map([...filed.pieces].map(([a, m]) => [m, a] as const));
    const byPath = new Map(sf.all.map((x) => [geometryKey(x[1]), x[0]] as const));
    const anchorOf = (m: PieceModel | undefined): string | null => (m === undefined ? null : (names.get(m) ?? null));
    this.#d = { deck, doc, fits: [], ink, anchorOf };
    this.#s = slideOf(this.#d, sf);
    this.#views = piecesByAnchor(filed.slide.pieces);
    this.#at = new Map(sf.all.flatMap((x): (readonly [string, Placed])[] => { const a = anchorOf(x[0]); return a === null || !this.#views.has(a) ? [] : [[a, x]]; }));
    this.anchors = [...this.#at.keys()];
    this.#geometry = slideGeometry(deck, sf.slide, i + 1, packMetrics(), (path) => anchorOf(byPath.get(geometryKey(path))) as AnchorId | null, sf.fit);
    this.#inkSeen = inkSeen(deck, [...this.#at].flatMap(([a, [m]]) => { const v = this.#views.get(a); return v === undefined ? [] : [[v, m] as const]; }), ink, new Map());
  }

  wrongWith(anchor: string): Misfit[] {
    const own = this.#at.get(anchor);
    if (own === undefined) return [];
    const over = this.#overOf(anchor);
    const outside = this.#outsideOf(anchor, own, over);
    return [...(over === null ? [] : [over]), ...this.#coversOf(anchor, own), ...(outside === null ? [] : [outside])];
  }

  #flagsOf([, path]: Placed): PieceGeometry {
    return this.#geometry.get(geometryKey(path)) ?? { fit: null, flags: [] };
  }
  #say(anchor: string, f: DeckFlag): string {
    const view = this.#views.get(anchor);
    return view === undefined ? "" : flagOn(view, f, this.#views).replace(/^⚑ /u, "");
  }

  /** An overrun of its own box, of its place or the slide's foot for a table, or of the panel its words are drawn on. */
  #overOf(anchor: string): Of<"over"> | null {
    const had = this.#overs.get(anchor);
    if (had !== undefined) return had;
    const own = this.#at.get(anchor);
    const over = own === undefined ? null : (this.#ownBox(anchor, own) ?? this.#ownTable(anchor, own) ?? this.#ownPanel(anchor, own));
    this.#overs.set(anchor, over);
    return over;
  }
  #ownTable(anchor: string, own: Placed): Of<"over"> | null {
    const f = this.#flagsOf(own).flags.find((x) => x.flag === "past_place");
    return f === undefined || f.by < SEEN ? null : { kind: "over", anchor, by: f.by, needs: f.foot + f.by - own[0].box.y, across: false, said: this.#say(anchor, f) };
  }
  #ownBox(anchor: string, own: Placed): Of<"over"> | null {
    const [p, , extent] = own;
    const { fit, flags } = this.#flagsOf(own);
    const known = flags.find((x) => x.flag === "overflows");
    if (known === undefined && !flags.some((x) => x.flag === "may_overflow")) return null;
    const f = known !== undefined && known.by > 0 ? known : this.#sureOver(own, fit);
    if (f === null) return this.#across(anchor, own);
    if (!shows(f.by, extent) || this.#isQuiet(p, fit) || (known !== undefined && runsPerhaps(this.#d, this.#s, anchor))) return null;
    const said = this.#say(anchor, f);
    return { kind: "over", anchor, by: f.by, needs: f.needs, across: false, said: known === undefined ? about(said) : said };
  }
  #isQuiet(p: PieceModel, fit: FitFact | null): boolean {
    if (this.#quiet === undefined) {
      const [nothing, isError] = [ontoNothing(this.#d.deck, this.#s.fit), withinError(this.#d.deck, this.#s.fit)];
      this.#quiet = (q, f) => nothing.has(q) || isError(q, f);
    }
    return this.#quiet(p, fit);
  }
  #bodyOf(path: readonly number[]): BodyFit | undefined {
    return this.#s.fit.fit.bodies.find((b) => b.cell === undefined && geometryKey(b.path) === geometryKey(path));
  }
  /** The overflow of words whose own face is not at hand, where they need more than their box has in any face; else null. */
  #sureOver([p, path]: Placed, fit: FitFact | null): Flag<"overflows"> | null {
    if (fit?.metrics !== "approximate" || fit.needs === null || fit.needs * LOWER <= fit.has || p.text === null) return null;
    const [{ deck }, { slide }] = [this.#d, this.#s.fit];
    const { w, h } = frameOf(slide, path, p);
    const box = { x: 0 as Emu, y: 0 as Emu, w, h };
    const least = layoutBody(p.text, { ...box, w: Math.round(w / NARROWER) as Emu }, deck, slide, { piece: path }, packMetrics());
    if (least.needs * LOWER <= fit.has) return null;
    return { flag: "overflows", by: (fit.needs - fit.has) as Emu, needs: fit.needs, ...bodyWays(deck, slide, path, p.text, box, packMetrics(), p.placeholder?.type ?? null) };
  }
  /** Words that do not break into lines and are wider than their box, where a viewer sees its sides. */
  #across(anchor: string, own: Placed): Of<"over"> | null {
    const [p, path, extent] = own;
    const layout = this.#bodyOf(path)?.layout;
    if (layout?.settings?.wrap !== "none" || extent === undefined || extent.turned || !(extent.opaque || p.outline)) return null;
    const { insets } = layout.settings;
    const has = extent.box.w - insets.l - insets.r;
    const isKnown = layout.metrics === "measured";
    if (layout.widest * (isKnown ? 1 : NARROWER) - has < SEEN) return null;
    const [by, needs] = [layout.widest - has, layout.widest + insets.l + insets.r];
    const said = `overflows its sides by ${inch(by)} in (needs ${inch(needs)} in), as its words are set not to break into lines: a box ${inch(by)} in wider or a smaller text size keeps them inside`;
    return { kind: "over", anchor, by, needs, across: true, said: isKnown ? said : about(said) };
  }
  /** Words past the foot of the wordless panel that they are drawn on. */
  #ownPanel(anchor: string, own: Placed): Of<"over"> | null {
    const { all } = this.#s.fit;
    const past = this.#s.clicks ? null : pastBand(all, all.indexOf(own), this.#d.anchorOf);
    if (past === null || !shows(past.by, own[2]) || fadesOut(this.#d, this.#s, past.band) || pairMeant(this.#d, this.#s, anchor, past.band)) return null;
    return { kind: "over", anchor, by: past.by, needs: past.needs, across: false, said: past.fact };
  }

  #coversOf(anchor: string, own: Placed): Of<"covers">[] {
    if (this.#s.clicks) return [];
    const { all } = this.#s.fit;
    const overlaps = this.#flagsOf(own).flags.filter((x) => x.flag === "overlaps");
    // How far words run past the panel they are drawn on is told as that.
    const panel = overlaps.length === 0 ? undefined : pastBand(all, all.indexOf(own), this.#d.anchorOf)?.band;
    return overlaps.flatMap((f): Of<"covers">[] => {
      const [back, view] = [this.#at.get(f.other), this.#views.get(anchor)];
      if (back === undefined || view === undefined || f.other === panel) return [];
      const least = Math.min(f.w, f.h);
      if ((!shows(least, own[2]) && !shows(least, back[2])) || this.#isMeant(anchor, own, back, f) || !this.#inkSeen(view, f)) return [];
      return [{ kind: "covers", anchor, other: f.other, w: f.w, h: f.h, said: this.#say(anchor, f) }];
    });
  }
  /** What a piece draws; of one whose words are told to run over, what of it stands in its box. */
  #drawnBy(anchor: string, [, , e]: Placed): Box | null {
    if (e?.extent == null) return null;
    return this.#overOf(anchor) === null ? e.extent : intersect(e.extent, e.box);
  }
  /** Whether two pieces stand on one another on purpose, or only by what one's words run over. */
  #isMeant(anchor: string, front: Placed, back: Placed, f: Flag<"overlaps">): boolean {
    const [d, s] = [this.#d, this.#s];
    // Words with nothing behind them on a picture or a chart are its caption or a label.
    if (!f.covers && PICTURED.has(back[0].kind) && !PICTURED.has(front[0].kind)) return true;
    const [a, b] = [this.#drawnBy(anchor, front), this.#drawnBy(f.other, back)];
    const i = a === null || b === null ? null : intersect(a, b);
    if (i === null || i.w <= LEAST_MET || i.h <= LEAST_MET) return true;
    const { fill, text } = front[0];
    if (typeof fill === "object" && coverOf(fill) <= SHEER && bodyWords(text) === "") return true;
    return onPurpose(d, s, !f.covers, [back, front], true) || pairMeant(d, s, anchor, f.other) || this.#isGhost(back) || this.#isGhost(front);
  }
  /** Words with no ground of their own in nearly the colour of what is behind them. */
  #isGhost([p, path]: Placed): boolean {
    const [{ deck, doc }, { fit: sf }] = [this.#d, this.#s];
    const colors = colorsOf(deck, deck.slides.indexOf(sf.slide));
    if (p.text === null || p.fill !== "none" || colors === null) return false;
    const xml = (part: string): string => packagePart(doc, part)?.xml?.text ?? "";
    const ground = groundsOf({ deck, doc, xml, pixels: pixelsIn(doc) }, sf, colors).get(p)?.on.rgb ?? null;
    const inks = ground === null ? [] : inksOf(deck, sf, { piece: path }, p.text, ground);
    return ground !== null && inks.length > 0 && inks.every((ink) => contrast(ink.rgb, ground) < GHOST);
  }

  /** What a viewer loses of a piece past the slide's edge; what words run over by is told as that. */
  #outsideOf(anchor: string, own: Placed, over: Of<"over"> | null): Of<"outside"> | null {
    const [p, path, e] = own;
    const f = this.#flagsOf(own).flags.find((x) => x.flag === "off_slide");
    if (f?.wholly === true) return this.#s.clicks ? null : { kind: "outside", anchor, side: f.side, by: f.by, wholly: true, said: this.#say(anchor, f) };
    if (e === undefined || over !== null) return null;
    const words = p.kind === "group" ? null : this.#lettersPast(own);
    if (words !== null) return { kind: "outside", anchor, ...words, wholly: false, said: `its words run ${inch(words.by)} in past the slide's ${words.side} edge` };
    const view = this.#views.get(anchor);
    if (f === undefined || view === undefined || !leaves(this.#s.fit, path).some((x) => this.#isCut(x, f.side)) || !this.#inkSeen(view, f)) return null;
    return { kind: "outside", anchor, side: f.side, by: f.by, wholly: false, said: this.#say(anchor, f) };
  }
  /** How far a box reaches past each edge of the slide, the furthest first. */
  #past({ x, y, w, h }: Box): { readonly side: Edge; readonly by: number }[] {
    const { cx, cy } = this.#d.deck.size;
    return [{ side: "left" as const, by: -x }, { side: "right" as const, by: x + w - cx }, { side: "top" as const, by: -y }, { side: "bottom" as const, by: y + h - cy }].filter((s) => s.by > 0).toSorted((a, b) => b.by - a.by);
  }
  /** Of a face whose widths are not known, the letters that are past an edge in any. */
  #lettersPast([p, path, e]: Placed): { readonly side: Edge; readonly by: number } | null {
    const isKnown = this.#bodyOf(path)?.layout.metrics !== "approximate";
    const past = (e?.words ?? []).flatMap((l) => this.#past(inkOf(l, wordsIn(p))).filter((s) => s.by > (isKnown ? HAIR : Math.max(SEEN, (1 - NARROWER) * (s.side === "left" || s.side === "right" ? l.w : (e?.text?.h ?? 0))))));
    return past.toSorted((a, b) => b.by - a.by)[0] ?? null;
  }
  /** Whether a picture, a table, a chart or a box with words is cut by the edge; one along a whole side of the slide, or past two opposite ones, runs off it on purpose. */
  #isCut({ model, extent: e }: Piece, side: Edge): boolean {
    const isSeen = e.content || (e.text !== null && (e.opaque || model.outline));
    const { cx, cy } = this.#d.deck.size;
    const { x, y, w, h } = e.box;
    const isAcross = side === "left" || side === "right";
    const isWhole = isAcross ? y <= SEEN && y + h >= cy - SEEN : x <= SEEN && x + w >= cx - SEEN;
    const isThrough = isAcross ? x < 0 && x + w > cx : y < 0 && y + h > cy;
    return isSeen && (this.#past(e.box)[0]?.by ?? 0) >= SEEN && (model.kind === "table" || !(isWhole || isThrough));
  }
}

const PICTURED: ReadonlySet<string> = new Set(["picture", "chart"]);
/** Pieces that meet by no more than this, 0.05 in, on either axis do not stand on one another (core/fit overlap.ts). */
const LEAST_MET = 45_720;
