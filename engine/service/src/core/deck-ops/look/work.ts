// One look batch's working state. It holds deck-write's DeckWork, whose bodies, part plan, classes, claims and
// declared units the text of a paragraph goes through, and beside it what the look ops write outside a paragraph: per
// piece its box, fill, alt text and image; per list level of a master, a layout or a shape its look; per theme its
// colours and faces; new media; copies; and restacks. Ops plan into it against the draft the batch names; nothing is
// written until every op has passed its guards.
import type { DeckDeparture, DeckNote } from "@agentic-office/contracts";
import type {
  AnchorId,
  Box,
  ClassId,
  Emu,
  FileId,
  OpId,
  PartName,
  SlideKey,
  ThemeSlot,
} from "@agentic-office/types";
import type { DeckAnchorEdits } from "../../anchors/deck-inherit.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { Member } from "../../pieces/members.ts";
import type { DeckState } from "../../pieces/state.ts";
import type { Crop, PieceModel, SlideModel, Xfrm } from "../../pml/index.ts";
import { DeckWork, type DeckWriteContext } from "../../deck-write/work.ts";
import type { LineSet } from "./line-look.ts";
import type { Scope } from "./match.ts";
import type { Anchored, Outline } from "./look-props.ts";
import { EMPTY_SET, merged, type LookSet, type Paint } from "./sets.ts";

/** One of the session's files that deck.picture's `image` names, read by the session before the batch. */
export interface LookImage {
  readonly name: string;
  readonly bytes: Uint8Array;
}
export interface LookContext extends DeckWriteContext {
  /** The session's images by FileId; the refusal of a missing one lists their names. */
  readonly images: ReadonlyMap<FileId, LookImage>;
}

/** A piece by its p:cNvPr id and one of its connection sites. */
export interface GluedTo {
  readonly id: number;
  readonly idx: number;
}

/** What a batch writes on one piece outside its text. */
export interface PieceEdit {
  readonly slide: SlideModel;
  readonly piece: PieceModel;
  /**
   * The piece's own a:off and a:ext, in its parent's space, a group's child space where it changes, and a connector's
   * turn and flips; "remove": it takes its layout's place again.
   */
  xfrm?:
    | {
        readonly x: Emu;
        readonly y: Emu;
        readonly cx: Emu;
        readonly cy: Emu;
        readonly child?: Xfrm["child"];
        readonly turn?: Pick<Xfrm, "rot" | "flipH" | "flipV">;
      }
    | "remove";
  /** A connector's preset and its adjusts, adj1 first. */
  run?: { readonly preset: string; readonly adjusts: readonly number[] };
  /** The piece and the site each end of a connector is glued to; null takes the end off. */
  glue?: { readonly start?: GluedTo | null; readonly end?: GluedTo | null };
  /** What it sets on a connector's a:ln. */
  line?: LineSet;
  fill?: Paint | "none";
  outline?: Outline | "none";
  anchored?: Anchored;
  alt?: string;
  /** p:cNvPr title; "" takes it out. */
  altTitle?: string;
  /** p:cNvPr's a:hlinkClick as its XML; null takes it out. */
  link?: string | null;
  blip?: { readonly embed: string; readonly crop: Crop | null };
  /** The shrink its a:normAutofit stores, in percent; 100 drops the stored scale and line reduction. */
  scale?: number;
  /** p:cNvPr id and name, which a copy takes (place-row.ts). */
  id?: number;
  name?: string;
}

/**
 * A piece an op adds, as a copy of one: written after the element of `after`, in front of the slide's pieces where that
 * is null, its anchor at `to`.
 */
export interface AddedPiece {
  readonly op: OpId;
  readonly slide: SlideModel;
  readonly after: PieceModel | null;
  readonly xml: string;
  readonly anchor: AnchorId;
  readonly kind: "piece" | "member";
  /** After the anchor of the piece it is written after, or of the copy before it there; else last on its slide. */
  readonly to: { readonly after: AnchorId } | { readonly lastIn: AnchorId };
}

/** Where a list level lives: a list style element, or a text body that holds none yet. */
export type LevelAt =
  | { readonly list: number }
  /** A txBody with no a:lstStyle: one is written after its a:bodyPr. */
  | { readonly body: number };
export interface LevelEdit {
  readonly part: PartName;
  readonly at: LevelAt;
  /** 1 to 9. */
  readonly level: number;
  set: LookSet;
}

export interface ThemeEdit {
  readonly part: PartName;
  readonly colors: Map<ThemeSlot, string>;
  major?: string;
  minor?: string;
}

export interface NewMedia {
  readonly part: PartName;
  readonly bytes: Uint8Array;
  /** The extension's Default content type, written when the package has none for it. */
  readonly ext: string;
  readonly contentType: string;
}

/** A parent's pieces in a new order: indexes of its children as they stood, front last. */
export interface Restack {
  readonly slide: SlideModel;
  /** The group's spTree path; [] for the slide's own tree. */
  readonly parent: readonly number[];
  order: number[];
  /** The last op that restacked it. */
  op: OpId;
}

/** What the written draft must show of one paragraph or piece, read back as the class compares it. */
export interface Want {
  readonly op: OpId;
  readonly anchor: AnchorId;
  /** "face" by lower-case name, colour by reference or upper-case hex. */
  readonly look: Readonly<Record<string, string>>;
}

export interface LookFacts {
  readonly pieces: {
    op: OpId;
    anchor: AnchorId;
    before: Box | null;
    after: Box | null;
    what: string;
    led?: "arrow" | "label";
  }[];
  readonly departures: { added: DeckDeparture[]; fixed: DeckDeparture[]; left: DeckDeparture[] };
  /** Class and theme writes with their reach, as the card's deckWide lists them. */
  readonly deckWide: string[];
  /** Each member a class write moved, with the look it took in words: "colour accent1". */
  readonly members: { anchor: AnchorId; look: string }[];
  /** Each class write and the members that took its look: a claim on the class or one member covers them all. */
  readonly classes: { id: ClassId; members: AnchorId[] }[];
  readonly said: string[];
  readonly removedWith: string[];
  readonly notes: DeckNote[];
}

type Moved = DeckAnchorEdits["moved"][number];

export class LookWork {
  readonly d: DeckWork;
  readonly ctx: LookContext;
  readonly pieces: Map<string, PieceEdit> = new Map();
  readonly levels: Map<string, LevelEdit> = new Map();
  readonly themes: Map<string, ThemeEdit> = new Map();
  readonly media: NewMedia[] = [];
  readonly restacks: Map<string, Restack> = new Map();
  readonly added: AddedPiece[] = [];
  /** The pieces the batch places itself, which follow no other: a caption with a place of its own. */
  readonly placed: Set<AnchorId> = new Set();
  /** Splices no other edit reaches: the file's properties, its runs' language (file.ts), a cell's a:tcPr. */
  readonly parts: Map<PartName, XmlSplice[]> = new Map();
  readonly moved: Moved[] = [];
  readonly wants: Want[] = [];
  /** The pieces whose fit the result reports, by slide. */
  readonly fit: Map<SlideKey, Set<AnchorId>> = new Map();
  /** The share of their size a row's words are written at, so that they fit it (row-fit.ts); 1: as they are. */
  share = 1;
  /** Class writes: their reach and the members that keep a departure are read off the written draft. */
  readonly classWrites: { op: OpId; id: ClassId; set: LookSet; members: readonly Member[] }[] = [];
  /** Pictures written: the image's SHA-256, null for alt text only, and the alt text, checked on the written draft. */
  readonly pictures: {
    op: OpId;
    anchor: AnchorId;
    digest: string | null;
    alt: string;
    altTitle?: string | undefined;
    link?: string | undefined;
  }[] = [];
  /** Match scopes, whose departures left the receipt lists. */
  readonly matches: { op: OpId; scope: Scope }[] = [];
  /** Theme writes: the slides of the masters each reaches. */
  readonly themeReach: Set<number> = new Set();
  readonly facts: LookFacts = {
    pieces: [],
    departures: { added: [], fixed: [], left: [] },
    deckWide: [],
    members: [],
    classes: [],
    said: [],
    removedWith: [],
    notes: [],
  };

  constructor(state: DeckState, ctx: LookContext) {
    this.d = new DeckWork(state, ctx);
    this.ctx = ctx;
  }

  get state(): DeckState {
    return this.d.state;
  }

  opId(index: number): OpId {
    return this.d.opId(index);
  }

  piece(slide: SlideModel, piece: PieceModel): PieceEdit {
    const key = `${slide.part}|${piece.src.token}`;
    let e = this.pieces.get(key);
    if (e === undefined) {
      e = { slide, piece };
      this.pieces.set(key, e);
    }
    return e;
  }

  /** A list level's edit, the set merged over what earlier ops of the batch set there. */
  level(part: PartName, at: LevelAt, level: number, set: LookSet): void {
    const key = `${part}|${"list" in at ? `l${at.list}` : `b${at.body}`}|${level}`;
    const e = this.levels.get(key);
    if (e === undefined) this.levels.set(key, { part, at, level, set: merged(EMPTY_SET, set) });
    else e.set = merged(e.set, set);
  }

  theme(part: PartName): ThemeEdit {
    let e = this.themes.get(part);
    if (e === undefined) {
      e = { part, colors: new Map() };
      this.themes.set(part, e);
    }
    return e;
  }

  restack(slide: SlideModel, parent: readonly number[], count: number): Restack {
    const key = `${slide.key}|${parent.join(".")}`;
    let r = this.restacks.get(key);
    if (r === undefined) {
      r = { slide, parent, order: Array.from({ length: count }, (_, k) => k), op: this.opId(0) };
      this.restacks.set(key, r);
    }
    return r;
  }

  splice(part: PartName, s: XmlSplice): void {
    this.parts.set(part, [...(this.parts.get(part) ?? []), s]);
  }

  slideNumber(slide: SlideModel): number {
    return this.d.slideNumber(slide);
  }

  changed(slide: SlideModel, anchor: AnchorId | null): void {
    if (anchor === null) return;
    this.fit.set(slide.key, (this.fit.get(slide.key) ?? new Set()).add(anchor));
  }
}
