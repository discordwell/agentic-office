// One batch's working state: the draft it names, the bodies it edits, the pieces it deletes and adds, the notes slides
// it creates, the anchor edits it declares, and the facts its receipt prints. Ops plan into it against the draft
// before the batch; nothing is written until every op has passed its guards.
import type { DeckNote, FontMetricsSource, Mark } from "@agentic-office/contracts";
import type { LinkSpan } from "@agentic-office/contracts/marks";
import type {
  AnchorId,
  Box,
  DeckNodeKind,
  DraftRev,
  FileId,
  OpId,
  PartName,
  ProposalId,
  SlideKey,
} from "@agentic-office/types";
import { bindDeckAnchors, type BoundDeck } from "../anchors/deck-bind.ts";
import { issuedBy, mintForOp } from "../anchors/mint.ts";
import { textClasses, type ClassSet } from "../pieces/classes.ts";
import type { DeckState } from "../pieces/state.ts";
import type { SlideModel } from "../pml/index.ts";
import type { BlockMove, BookCell } from "../charts/index.ts";
import type { DeletedPiece } from "../deck-refs/holders.ts";
import type { XmlSplice } from "../xml/patch.ts";
import { BodyWork } from "./body.ts";
import { ShapeIds } from "./ids.ts";
import type { Para } from "./para.ts";
import type { LikeDeck } from "../forms/index.ts";
import { PartPlan } from "./parts.ts";
import type { BodyLoc } from "./units.ts";

export interface DeckWriteContext {
  /** The draft whose anchors and texts the batch names. */
  readonly base: DraftRev;
  /** The draft the batch makes. */
  readonly draft: DraftRev;
  readonly proposal: ProposalId;
  /** The id of the batch's first op; op k is firstOp + k. */
  readonly firstOp: OpId;
  /** false: classes are off (the arm table's `classes`). */
  readonly classes: boolean;
  /** Part names earlier ops of the proposal used. */
  readonly usedParts: ReadonlySet<string>;
  readonly fonts: FontMetricsSource;
  /** The session's images an add_picture names, by file. */
  readonly images?: ReadonlyMap<FileId, { readonly name: string; readonly bytes: Uint8Array }>;
  /** The deck a deck made in another's look is like (forms/source.ts), read when first asked; absent or null for none. */
  readonly like?: () => LikeDeck | null;
  /** Nothing changes to suit what the ops ask (DocPolicy.onlyAsked). */
  readonly onlyAsked?: true;
  /** «», anchors and tags in new text are words (DocPolicy.literalText). */
  readonly literal?: true;
}

/** A member of a new group, with its paragraphs' anchors when it holds several, and a group's own members. */
export interface NewMember {
  readonly anchor: AnchorId;
  readonly paragraphs: readonly AnchorId[];
  readonly members?: readonly NewMember[];
}

/** A piece the batch adds at the front of its slide: a text box or a table. */
export interface NewPiece {
  readonly op: OpId;
  readonly slide: SlideModel;
  readonly xml: string;
  readonly anchor: AnchorId;
  readonly paragraphs: readonly AnchorId[];
  readonly id: number;
  /** A table's cell anchors, row by row. */
  readonly cells?: readonly (readonly AnchorId[])[];
  /** A group's members, in order. */
  readonly members?: readonly NewMember[];
}
/** A table whose grid an op wrote again: its frame's new XML, where each old row and column went, its new cells. */
export interface TableRewrite {
  readonly op: OpId;
  readonly slide: SlideModel;
  readonly anchor: AnchorId;
  readonly from: number;
  readonly to: number;
  readonly xml: string;
  /** Each old row's and column's new index; null for one the op deleted. */
  readonly rows: readonly (number | null)[];
  readonly cols: readonly (number | null)[];
  readonly made: readonly {
    readonly anchor: AnchorId;
    readonly row: number;
    readonly col: number;
  }[];
}
/** A notes slide the batch creates for a slide that has none. */
export interface NewNotes {
  readonly op: OpId;
  readonly slide: SlideModel;
  readonly paragraphs: readonly { readonly para: Para; readonly links: readonly LinkSpan[] }[];
  readonly anchors: readonly AnchorId[];
}

/**
 * A unit an op wrote, with what the op meant it to hold. apply.ts checks the written draft against it, then declares
 * the unit's line for the effect guard.
 */
export interface Declared {
  readonly op: OpId;
  readonly anchor: AnchorId;
  readonly kind: DeckNodeKind;
  /** Its plain text after the op; null where the op sets none. */
  readonly text: string | null;
  readonly box: Box | null;
  /** The parts and addresses the links the op wrote on its words name. */
  readonly links?: readonly string[];
  /** The level the op gave or kept, 1 to 9. */
  readonly level?: number;
  /** What each span format set: each mark on or off over [from, to) of the text, and the colour it wrote there. */
  readonly marks?: readonly {
    readonly from: number;
    readonly to: number;
    readonly set: readonly (readonly [Mark, boolean])[];
    readonly color?: { readonly ref: string } | { readonly rgb: string };
  }[];
}

export interface Facts {
  readonly words: {
    op: OpId;
    anchor: AnchorId;
    before: string;
    after: string;
    landed: { inserted: number; deleted: number };
  }[];
  readonly removedWith: string[];
  readonly said: string[];
  readonly notes: DeckNote[];
  readonly declared: Declared[];
  readonly made: {
    op: OpId;
    anchor: AnchorId;
    kind: DeckNodeKind;
    slide: number;
    label: string;
    from: AnchorId | null;
  }[];
  /** The span formats the card lists. */
  readonly formats: { op: OpId; anchor: AnchorId; text: string; set: string }[];
  /** New pieces with their boxes, for the receipt's piece lines. */
  readonly pieces: {
    op: OpId;
    anchor: AnchorId;
    before: Box | null;
    after: Box | null;
    what: string;
  }[];
}

/** A passage an op took in a text several ops write (passages.ts), by offsets in the text before the batch. */
export interface Passage {
  readonly op: number;
  readonly from: number;
  readonly to: number;
  /** What the op wrote over [from, to). */
  readonly words: string;
}

/** A text several ops write: words or span formats, never one of each; the text before the batch; their passages. */
export interface Passages {
  readonly kind: "words" | "format";
  readonly before: string;
  readonly taken: Passage[];
}

/** The links two writes of one unit gave it. */
export function linksOfBoth(
  a: Pick<Declared, "links"> | undefined,
  b: Pick<Declared, "links">,
): Pick<Declared, "links"> {
  const links = [...(a?.links ?? []), ...(b.links ?? [])];
  return links.length === 0 ? {} : { links };
}

export class DeckWork {
  readonly state: DeckState;
  readonly bound: BoundDeck;
  readonly plan: PartPlan;
  readonly ctx: DeckWriteContext;
  readonly classes: ClassSet;
  readonly bodies: Map<string, BodyWork> = new Map();
  readonly deleted: Map<SlideKey, DeletedPiece[]> = new Map();
  readonly pieces: NewPiece[] = [];
  readonly tables: TableRewrite[] = [];
  /** Whether a table of the batch writes the theme's table style into ppt/tableStyles.xml. */
  themeStyle = false;
  readonly notes: Map<SlideKey, NewNotes> = new Map();
  /** The units ops removed; anchors.ts places what they moved and made against the final order. */
  readonly anchors: { removed: { op: OpId; anchor: AnchorId }[] } = { removed: [] };
  readonly facts: Facts = {
    words: [],
    removedWith: [],
    said: [],
    notes: [],
    declared: [],
    made: [],
    formats: [],
    pieces: [],
  };
  readonly shapeIds: ShapeIds = new ShapeIds();
  /** The relationships the batch's links on words made, by their part and target, each made once. */
  readonly linkIds: Map<string, string> = new Map();
  /** Part names this batch's new parts took, so a second new chart takes the next. */
  readonly newNames: string[] = [];
  /** The cells each chart's embedded workbook is given, by its part, in the batch's order, with the chart's anchor. */
  readonly chartCells: Map<
    PartName,
    { readonly anchor: AnchorId; readonly cells: BookCell[]; readonly moves: BlockMove[] }
  > = new Map();
  /** Which op wrote each paragraph and piece, for batch_overlap; `covered`: deleted as a new piece's box covers it. */
  readonly claims: Map<
    string,
    { readonly op: number; readonly anchor: AnchorId; readonly covered?: boolean }
  > = new Map();
  /** The passages several ops took in one paragraph or chart text, by its claim key (passages.ts). */
  readonly passages: Map<string, Passages> = new Map();
  /** Each chart text's splices by its claim key, put in the plan after every op: a later op on it replaces them. */
  readonly chartTexts: Map<string, { readonly part: PartName; readonly splices: XmlSplice[] }> =
    new Map();
  private readonly issued: Set<AnchorId>;
  private readonly counters: Map<OpId, number> = new Map();

  constructor(state: DeckState, ctx: DeckWriteContext) {
    this.state = state;
    this.bound = bindDeckAnchors(state.deck, state.anchors);
    this.plan = new PartPlan(state.doc);
    this.ctx = ctx;
    this.classes = textClasses(state.deck);
    this.issued = issuedBy(state.anchors);
  }

  opId(index: number): OpId {
    return (this.ctx.firstOp + index) as OpId;
  }

  /** The next anchor op `op` makes: from the proposal, the op and a count, so a replay mints it again. */
  mint(op: OpId): AnchorId {
    const k = this.counters.get(op) ?? 0;
    this.counters.set(op, k + 1);
    const a = mintForOp(this.ctx.proposal, op, k, this.issued);
    this.issued.add(a);
    return a;
  }

  body(loc: BodyLoc): BodyWork {
    let b = this.bodies.get(loc.key);
    if (b === undefined) {
      b = new BodyWork(loc, this.plan.tokens(loc.part));
      this.bodies.set(loc.key, b);
    }
    return b;
  }

  /**
   * Claims a unit for op `index`; null when it is free, else the batch_overlap refusal. Pieces claim
   * `piece:<slide>:<path>`, paragraphs `para:<body>:<index>`; a paragraph inside a deleted piece is claimed by both.
   */
  claim(
    key: string,
    index: number,
    anchor: AnchorId,
  ): { code: "batch_overlap"; first: number; second: number; anchor: AnchorId } | null {
    const had = this.claims.get(key);
    if (had !== undefined && had.op !== index)
      return { code: "batch_overlap", first: had.op, second: index, anchor };
    this.claims.set(key, { op: index, anchor });
    return null;
  }

  /**
   * Declares a unit; a later write of the same unit by the same op, such as a second level change, replaces it, and
   * keeps the links the ones before it wrote.
   */
  declare(d: Declared): void {
    const k = this.facts.declared.findIndex((x) => x.anchor === d.anchor);
    const had = this.facts.declared[k];
    if (had === undefined) this.facts.declared.push(d);
    else this.facts.declared[k] = { ...had, ...d, ...linksOfBoth(had, d) };
  }

  /** Cells a chart's embedded workbook takes, and the blocks its tables follow. */
  chartBook(
    book: PartName,
    anchor: AnchorId,
    cells: readonly BookCell[],
    moves: readonly BlockMove[] = [],
  ): void {
    const had = this.chartCells.get(book);
    if (had === undefined)
      this.chartCells.set(book, { anchor, cells: [...cells], moves: [...moves] });
    else {
      had.cells.push(...cells);
      had.moves.push(...moves);
    }
  }

  slideNumber(slide: SlideModel): number {
    return this.state.deck.slides.findIndex((s) => s.key === slide.key) + 1;
  }
}

export const paraKey = (loc: BodyLoc, p: number): string => `para:${loc.key}:${p}`;
