// What each slide master draws under its slides, read from the file's own model for master.md: its own pieces, one
// that every master holds alike named once, the slides that take them, the layouts and slides that hide them, and its
// footer, date and slide number places.
import type { AnchorId, Box } from "@agentic-office/types";
import { loneColours, masterPieces, plainText, type LoneColour, type MasterPiece } from "@agentic-office/service/core/pieces";
import type { DeckModel, MasterModel, PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import type { FolderDeck, InchBox } from "@agentic-office/service/ao/deck";
import { inches, offered, type Offered } from "./master-room.ts";
import { picturesOf, type PictureLine } from "./master-pictures.ts";
import { wordsOf, type WordsLine } from "./master-words.ts";
import { drawsMaster, seenOf, type Seen, type SeenCtx } from "./master-seen.ts";

/** A piece as master.md names it. */
export interface OwnPiece {
  /** The first master's own anchor for it. */
  readonly anchor: string;
  /** Its anchor on each master it stands for, its own first. */
  readonly targets: readonly string[];
  readonly kind: PieceModel["kind"];
  readonly name: string;
  readonly box: InchBox | null;
  readonly alt: string;
  /** Its words where they are one paragraph, which its line holds; null for none, or more (`MasterFacts.words`). */
  readonly words: string | null;
  /** The labels of the masters that hold it. */
  readonly masters: readonly string[];
  /** What the slides that draw it hold over it, and of the same picture. */
  readonly seen: Seen;
}

/** A layout or a slide that hides its master's pieces: the slides it is so on. */
export interface Hidden {
  /** The layout's name; null where the slide itself hides them. */
  readonly layout: string | null;
  readonly slides: readonly number[];
}

export interface MasterBlock {
  readonly label: string;
  /** Its slides, by number. */
  readonly slides: readonly number[];
  /** Those of them that draw its pieces. */
  readonly draws: readonly number[];
  readonly hidden: readonly Hidden[];
  /** Its layouts the slides use, by name. */
  readonly layouts: readonly string[];
  /** Its pieces that not every master holds. */
  readonly pieces: readonly OwnPiece[];
  readonly places: readonly { readonly name: string; readonly box: InchBox }[];
}

export interface MasterFacts {
  /** The pieces every master of the deck holds alike. */
  readonly shared: readonly OwnPiece[];
  /** The masters the slides use, in the file's order. */
  readonly used: readonly MasterBlock[];
  /** The labels of the masters no slide uses. */
  readonly idle: readonly string[];
  /** Every master's label, in the file's order. */
  readonly labels: readonly string[];
  /** The words the masters and layouts draw. */
  readonly words: readonly WordsLine[];
  /** The pictures the layouts draw. */
  readonly pictures: readonly PictureLine[];
  /** The colours one slide alone draws. */
  readonly lone: readonly LoneColour[];
  /** Each layout's places for a list whose words take no bullet there, by its name. */
  readonly plain: Readonly<Record<string, readonly string[]>>;
  /** Where a new picture of the example's size is clear on every slide; null where no corner has room. */
  readonly free: Offered | null;
}

/** The size of the example a new picture's line is given in, in inches. */
const EXAMPLE = { w: 1.2, h: 0.5 };

export const NO_MASTERS: MasterFacts = { shared: [], used: [], idle: [], labels: [], words: [], pictures: [], lone: [], plain: {}, free: null };

const FOOT: Readonly<Record<string, string>> = { ftr: "footer", dt: "date", sldNum: "slide number" };

const drawnText = (p: PieceModel): string | null => {
  const words = (p.text?.paragraphs ?? []).map(plainText).join(" ").trim();
  return words === "" ? null : words;
};

/** What makes a piece of one master and one of another the same drawing: all that master.md shows of them but a name. */
const drawnAs = (p: PieceModel): string =>
  JSON.stringify([p.kind, p.box, p.alt ?? "", p.picture?.media ?? null, drawnText(p), p.fill]);

const ownPiece = (own: readonly MasterPiece[], x: MasterPiece, seen: Seen): OwnPiece => ({
  anchor: x.anchor,
  targets: own.map((o) => o.anchor),
  kind: x.piece.kind,
  name: x.piece.name,
  box: x.piece.boxFrom === "none" ? null : inches(x.piece.box),
  alt: x.piece.alt ?? "",
  words: (x.piece.text?.paragraphs.length ?? 0) > 1 ? null : drawnText(x.piece),
  masters: own.map((o) => o.master.label),
  seen,
});

/** Each piece every master holds alike, as the first master's with the others' that are the same drawing. */
function sharedBy(masters: readonly MasterModel[], all: readonly MasterPiece[]): MasterPiece[][] {
  const left = masters.map((m) => all.filter((x) => x.master === m));
  return (left[0] ?? []).flatMap((x) => {
    const same = left.map((own) => own.find((o) => drawnAs(o.piece) === drawnAs(x.piece)));
    if (same.some((o) => o === undefined)) return [];
    const group = same.flatMap((o) => o ?? []);
    // Two alike on one master are two on each: each is taken once.
    group.forEach((o, i) => (left[i] = (left[i] ?? []).filter((y) => y !== o)));
    return [group];
  });
}

function hiddenOn(deck: DeckModel, m: MasterModel, of: readonly SlideModel[]): Hidden[] {
  const number = (s: SlideModel): number => deck.slides.indexOf(s) + 1;
  const layouts = m.layouts
    .filter((l) => !l.showMasterShapes)
    .map((l) => ({ layout: l.name, slides: of.filter((s) => s.layout === l.part).map(number) }));
  const own = of.filter((s) => !s.showMasterShapes).map(number);
  return [...layouts, ...(own.length === 0 ? [] : [{ layout: null, slides: own }])];
}

function blockOf(deck: DeckModel, m: MasterModel, pieces: readonly OwnPiece[]): MasterBlock {
  const of = deck.slides.filter((s) => s.master === m.part);
  const number = (s: SlideModel): number => deck.slides.indexOf(s) + 1;
  return {
    label: m.label,
    slides: of.map(number),
    draws: of.filter((s) => drawsMaster(m, s)).map(number),
    hidden: hiddenOn(deck, m, of),
    layouts: m.layouts.filter((l) => of.some((s) => s.layout === l.part)).map((l) => l.name),
    pieces,
    places: m.placeholders.flatMap((p) => {
      const name = FOOT[p.type];
      return name === undefined || p.box === null ? [] : [{ name, box: inches(p.box) }];
    }),
  };
}

/** The places a slide's lines fill with a list, as their names say. */
const LISTS = /^(?:content|left|right)(?: \d+)?$/u;

/** Those of each layout whose first level its own style, its master's or the master's body text gives no bullet. */
function plainPlaces(deck: DeckModel): Record<string, string[]> {
  const out: Record<string, string[]> = {};
  for (const m of deck.masters) {
    const body = m.placeholders.find((p) => p.type === "body")?.lstStyle?.get(1)?.bullet ?? m.txStyles.body?.get(1)?.bullet;
    for (const l of m.layouts) {
      const plain = l.placeholders.filter((p) => LISTS.test(p.name) && (p.lstStyle?.get(1)?.bullet ?? body)?.kind === "none").map((p) => p.name);
      if (plain.length > 0) out[l.name] = plain;
    }
  }
  return out;
}

export function masterFacts(deck: DeckModel, c: SeenCtx): MasterFacts {
  const seen = (own: readonly MasterPiece[]): Seen => seenOf(deck, c, own);
  const all = masterPieces(deck);
  const groups = sharedBy(deck.masters, all);
  const taken = new Set<AnchorId>(groups.flat().map((x) => x.anchor));
  // A deck with no slide yet takes its slides on any of them.
  const used = new Set((deck.slides.length === 0 ? deck.masters.map((m) => m.part) : deck.slides.map((s) => s.master)));
  const own = (m: MasterModel): OwnPiece[] =>
    all.filter((x) => x.master === m && !taken.has(x.anchor)).map((x) => ownPiece([x], x, seen([x])));
  return {
    shared: groups.flatMap((g) => (g[0] === undefined ? [] : [ownPiece(g, g[0], seen(g))])),
    used: deck.masters.filter((m) => used.has(m.part)).map((m) => blockOf(deck, m, own(m))),
    idle: deck.masters.filter((m) => !used.has(m.part)).map((m) => m.label),
    labels: deck.masters.map((m) => m.label),
    words: wordsOf(deck),
    pictures: picturesOf(deck),
    lone: loneColours(deck),
    plain: plainPlaces(deck),
    free: offered(deck, deck.masters, c.fits, EXAMPLE),
  };
}

/**
 * The projection with the colours that stand alone, the layouts' places with no bullet, and the slides and layouts that
 * draw none of their master's pieces.
 */
export function withFacts(deck: FolderDeck, f: MasterFacts): FolderDeck {
  const x = { ...deck, plain: f.plain, ...(f.lone.length === 0 ? {} : { alone: f.lone.map((c) => ({ rgb: c.rgb, slide: c.slide + 1 })) }) };
  const hidden = f.used.flatMap((b) => (b.pieces.length + f.shared.length === 0 ? [] : b.hidden));
  if (hidden.length === 0) return x;
  const slides = new Set(hidden.flatMap((h) => h.slides));
  return {
    ...x,
    slides: x.slides.map((s) => (slides.has(s.number) ? { ...s, hidesMaster: true } : s)),
    hiding: hidden.flatMap((h) => h.layout ?? []),
  };
}
