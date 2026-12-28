// What the construct writer shares with the batch's writer (ops/write.ts): one set of revision ids and anchors, the
// splices of each story part, the paragraph marks, and the effect. Run work is merged per run, so a control and a
// note on the same words rewrite each run once; parts the package gains and relationships are written at the end.
import type {
  ApplyContext,
  ConstructEffect,
  DocState,
  OpEffect,
} from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName } from "@agentic-office/types";
import type { CharSeg, Layout, TextSeg } from "../ops/layout.ts";
import {
  RelationshipIds,
  type NewRelationship,
  type PartRegistry,
  type PartEdit,
} from "../opc/index.ts";
import type { RevisionIds } from "../revisions/write/index.ts";
import type { RunWork } from "../revisions/write/runs.ts";
import type { Named, NotePartKind, WDoc } from "../wml/index.ts";
import type { XmlSplice } from "../xml/index.ts";
import type { ShownBy } from "../fields/write.ts";
import type { Edge } from "./edges.ts";
import type { OwnLook } from "./note-look.ts";
import type { LinkWork } from "./write-link.ts";

type Mutable<T> = { -readonly [K in keyof T]: T[K] extends readonly (infer E)[] ? E[] : T[K] };

export interface Host {
  readonly state: DocState;
  readonly wdoc: WDoc;
  readonly ctx: ApplyContext;
  readonly ids: RevisionIds;
  readonly issued: Set<AnchorId>;
  /** A story part's splices, read once. */
  part(name: PartName): { readonly n: Named; readonly splices: XmlSplice[] };
  /** Marks a paragraph's mark inserted or deleted, written with the batch's other marks. */
  mark(part: PartName, p: number, tag: "ins" | "del", op: OpId): void;
  readonly effect: Mutable<OpEffect>;
}

/** An insert in a run, ranked so wrappers nest: starts in plan order, ends in reverse, note references last. */
export interface RankedInsert {
  readonly insert: RunWork["inserts"][number];
  readonly rank: number;
}

/** The notes one kind of note gains in a batch, and the part they go in. */
export interface NotesWork {
  readonly kind: NotePartKind;
  /** The part, or its new name when the package lacks it. */
  readonly part: PartName;
  readonly exists: boolean;
  /** How the part's own notes look (note-look.ts). */
  readonly like: OwnLook | null;
  next: number;
  readonly xml: string[];
}

export class ConstructState {
  readonly host: Host;
  readonly rels: RelationshipIds;
  /** By part, then by run: the inserts each run takes. */
  readonly runs: Map<PartName, Map<number, RankedInsert[]>> = new Map();
  /** By part, then by run: the words the batch takes out of each, unmarked where the turn put the run in. */
  readonly cuts: Map<PartName, Map<number, { readonly dels: RunWork["dels"]; readonly drop: boolean }>> = new Map();
  readonly segs: Map<PartName, Map<number, TextSeg | CharSeg>> = new Map();
  /** By part: markup placed at a source offset, ranked as run inserts are. */
  readonly offsets: Map<PartName, { offset: number; xml: string; rank: number }[]> = new Map();
  readonly notes: Map<"fn" | "en", NotesWork> = new Map();
  /** By paragraph: the links the batch puts on its words and takes words of (write-link.ts). */
  readonly links: Map<string, LinkWork> = new Map();
  readonly registry: PartRegistry[] = [];
  readonly fresh: PartEdit[] = [];
  /** The file's media parts and those the batch adds, by what they hold (media.ts); null until one is asked for. */
  media: Map<string, PartName> | null = null;
  /** The bookmarks the batch gave places that references lead to (write-reference.ts). */
  readonly marked: Set<string> = new Set();
  /** By part: the splices of the file's property parts (write-properties.ts), each part written once. */
  readonly properties: Map<PartName, XmlSplice[]> = new Map();
  /** Names of parts this batch creates, lower case, so two creations never take one name. */
  readonly made: Set<string> = new Set();
  /** By anchor: the match-text regions the plans changed, for the effect's after text. */
  readonly changed: Map<
    AnchorId,
    { op: OpId; before: string; regions: { from: number; to: number; text: string }[] }
  > = new Map();

  /** By anchor: the fields a plan gave a value in the block, by their token (fields/write.ts). */
  readonly shown: ShownBy = new Map();

  constructor(host: Host) {
    this.host = host;
    this.rels = new RelationshipIds(host.state.doc);
  }

  /** The text segments of a paragraph's layout, which rewriteRun cuts at each insert. */
  laidOut(part: PartName, layout: Layout): void {
    const segs = this.segs.get(part) ?? new Map<number, TextSeg | CharSeg>();
    this.segs.set(part, segs);
    for (const seg of layout.segments)
      if (seg.k === "text" || seg.k === "char") segs.set(seg.leaf.el, seg);
  }

  insertInRun(part: PartName, run: number, insert: RunWork["inserts"][number], rank: number): void {
    const byRun = this.runs.get(part) ?? new Map<number, RankedInsert[]>();
    this.runs.set(part, byRun);
    byRun.set(run, [...(byRun.get(run) ?? []), { insert, rank }]);
  }

  cutInRun(part: PartName, run: number, span: RunWork["dels"][number], drop: boolean): void {
    const byRun = this.cuts.get(part) ?? new Map();
    this.cuts.set(part, byRun);
    byRun.set(run, { dels: [...(byRun.get(run)?.dels ?? []), span], drop });
  }

  /** Places markup at an edge: in its run's work, or as a splice at its offset. `rank` orders inserts at one place. */
  place(part: PartName, edge: Edge, xml: string, rank: number): void {
    if (edge.k === "run")
      this.insertInRun(part, edge.run, { at: edge.at, side: edge.side, xml }, rank);
    else {
      const list = this.offsets.get(part) ?? [];
      list.push({ offset: edge.offset, xml, rank });
      this.offsets.set(part, list);
    }
  }

  /** A relationship from `source`, with its id chosen now so markup can name it. */
  relate(source: PartName, rel: { readonly type: string; readonly url: string }): string {
    const id = this.rels.next(source);
    const also: NewRelationship[] = [{ ...rel, id }];
    this.registry.push({ source, fresh: [], also });
    return id;
  }

  propertyEdit(part: PartName, splice: XmlSplice): void {
    this.properties.set(part, [...(this.properties.get(part) ?? []), splice]);
  }

  declare(e: ConstructEffect): void {
    this.host.effect.constructs.push(e);
  }

  /** A change of a block's match text, as a region of it; a block named with no region keeps its text. */
  region(
    anchor: AnchorId,
    op: OpId,
    before: string,
    r: { from: number; to: number; text: string } | null,
  ): void {
    const had = this.changed.get(anchor) ?? { op, before, regions: [] };
    if (r !== null) had.regions.push(r);
    this.changed.set(anchor, had);
  }
}
