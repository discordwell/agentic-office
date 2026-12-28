// What of each step a redline can write with the batch writer, which writes inserted and deleted runs and paragraph
// marks only, and why the rest cannot be. A change is written whole or not at all, so accepting a redline never
// shows half of one. The checks that need the redline's stamp, another author's pending change, run in redline.ts.
import type { Unwritable, UnwritableKind } from "@agentic-office/contracts";
import type { Region } from "../ops/diff.ts";
import { layoutOf, type Layout } from "../ops/layout.ts";
import { present } from "../projection/present.ts";
import { endsContainer } from "../revisions/write/blocks.ts";
import { child, children, type Named, type Piece, type WDoc, type WPara } from "../wml/index.ts";
import { canonical, formatOf } from "./format.ts";
import { partners, placeAt, type Placement } from "./placement.ts";
import type { Item, Side } from "./sides.ts";
import type { Step, StoryCompare } from "./steps.ts";

export type Write =
  | {
      readonly k: "replace";
      readonly a: Item;
      readonly para: WPara;
      readonly layout: Layout;
      readonly regions: readonly Region[];
    }
  | { readonly k: "delete"; readonly a: Item; readonly para: WPara; readonly last: boolean }
  | {
      readonly k: "insert";
      readonly b: Item;
      readonly place: Extract<Placement, { k: "after" | "before" }>;
      readonly text: string;
      /** The earlier version's paragraph whose properties it takes, or null for none. */
      readonly like: Item | null;
    };

export interface Classified {
  readonly unwritable: readonly Unwritable[];
  readonly writes: readonly Write[];
}

const MARK_REVISIONS = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"]);

type Problem = { readonly kind: UnwritableKind; readonly detail: string };
const problem = (kind: UnwritableKind, detail: string): Problem => ({ kind, detail });

function paraOf(x: Item): WPara | null {
  return x.block.source.k === "p" ? x.block.source.para : null;
}

function marks(pieces: readonly Piece[]): boolean {
  return pieces.some(
    (p) =>
      p.k === "mark" ||
      ((p.k === "link" || p.k === "control") && marks(p.children)) ||
      (p.k === "field" && marks(p.result)),
  );
}

function links(pieces: readonly Piece[]): boolean {
  return pieces.some(
    (p) =>
      p.k === "link" ||
      (p.k === "control" && links(p.children)) ||
      (p.k === "field" && links(p.result)),
  );
}

/** What deleting a paragraph would take that a run deletion cannot: as delete_blocks refuses (ops/delete.ts). */
function deleteProblem(para: WPara, wdoc: WDoc): Problem | null {
  if (para.sect >= 0) return problem("section", "the paragraph ends a section");
  if (present(para.pieces, wdoc).units.length > 0)
    return problem("object", "the paragraph holds an object shown on its own");
  const kept = (pieces: readonly Piece[]): boolean =>
    pieces.some(
      (p) =>
        (p.k === "object" && p.note !== null) ||
        p.k === "control" ||
        (p.k === "field" && (p.construct === "field.simple" || kept(p.result))) ||
        (p.k === "link" && kept(p.children)),
    );
  if (kept(para.pieces))
    return problem(
      "object",
      "a note reference, content control or simple field stays when its runs go",
    );
  if (marks(para.pieces)) return problem("comment", "the paragraph holds a comment's marks");
  return null;
}

/** What a new paragraph written from text alone would lose of b's paragraph. */
function insertProblem(y: Item, para: WPara, a: Side, b: Side): Problem | null {
  if (y.text.includes("⟦"))
    return problem("object", "the block holds an object, a field or a note reference");
  if (marks(para.pieces)) return problem("comment", "the block holds a comment's marks");
  if (links(para.pieces)) return problem("needs_relationship", "the block holds a hyperlink");
  const style = para.styleId;
  if (style !== null && !a.view.wdoc.sheet.byId.has(style))
    return problem("needs_style", `style ${style}`);
  const num = para.numPr?.numId ?? null;
  if (
    num !== null &&
    num !== 0 &&
    !a.view.wdoc.numbering.nums.has(num) &&
    b.view.wdoc.numbering.nums.has(num)
  )
    return problem("needs_style", `numbering ${num}`);
  return null;
}

/** The regions of a changed pair, or why the writer cannot write them. */
function replaceWrite(x: Item, regions: readonly Region[], n: Named, wdoc: WDoc): Write | Problem {
  const para = paraOf(x);
  const layout = para === null ? null : layoutOf(para, wdoc, (el) => n.name[el] === "w:t");
  if (para === null || layout === null)
    return problem("object", "the block's markup does not lay out as its text");
  for (const r of regions) {
    if (r.text.includes("⟦") || r.text.includes("⟧"))
      return problem("object", "an object, a field or a note reference is added");
    const atom = layout.segments.find(
      (s) =>
        s.k === "atom" &&
        ((s.from < r.to && s.to > r.from) || (r.from === r.to && r.from > s.from && r.from < s.to)),
    );
    if (atom !== undefined)
      return problem("object", "an object, a field or a note reference changes");
  }
  return { k: "replace", a: x, para, layout, regions };
}

/**
 * The formatting a new paragraph written from text alone gets: the paragraph properties of the block it copies, and
 * one run with that block's paragraph-mark run properties (revisions/write/blocks.ts, newParagraphs).
 */
function writtenFormat(n: Named, like: WPara | null, text: string): string {
  const pPr = like === null ? -1 : child(n, like.at, "w:pPr");
  const mark = pPr < 0 ? -1 : child(n, pPr, "w:rPr");
  const kept =
    mark < 0 ? [] : children(n, mark).filter((c) => !MARK_REVISIONS.has(n.name[c] ?? ""));
  const rPr = kept.length === 0 ? "" : `<w:rPr >${kept.map((c) => canonical(n, c)).join("")}</>`;
  return `${canonical(n, pPr)}\u0001${text === "" ? "" : `|${rPr}`}`;
}

/**
 * The paragraph a new block copies its properties from: one of the paired story of a (`na`, its markup) with b's
 * paragraph properties, nearest first.
 */
function likeOf(
  na: Named | undefined,
  scopeItems: readonly Item[],
  y: Item,
  near: Item,
  nb: Named,
): Item | null {
  const para = paraOf(y);
  if (para === null) return null;
  const want = canonical(nb, child(nb, para.at, "w:pPr"));
  if (na === undefined) return null;
  const same = scopeItems.filter((x) => {
    const p = paraOf(x);
    return x.cls === "text" && p !== null && canonical(na, child(na, p.at, "w:pPr")) === want;
  });
  const before = same.filter((x) => x.index <= near.index).at(-1);
  return before ?? same[0] ?? (paraOf(near) !== null && near.cls === "text" ? near : null);
}

export class Classifier {
  readonly unwritable: Unwritable[] = [];
  readonly writes: Write[] = [];
  #pairs: { readonly b: ReadonlyMap<number, Item>; readonly a: ReadonlyMap<number, number> } | null = null;
  private readonly gone = new Set<string>();

  private readonly c: StoryCompare;
  private readonly a: Side;
  private readonly b: Side;

  constructor(c: StoryCompare, a: Side, b: Side) {
    this.c = c;
    this.a = a;
    this.b = b;
  }

  /** The pairs of the story by b's item and by a's, for a block put in or taken out. */
  private get pairs(): { readonly b: ReadonlyMap<number, Item>; readonly a: ReadonlyMap<number, number> } {
    if (this.#pairs === null) {
      const b = partners(this.c);
      this.#pairs = { b, a: new Map([...b].map(([j, x]) => [x.index, j])) };
    }
    return this.#pairs;
  }

  private list(
    kind: UnwritableKind,
    before: Item | null,
    after: Item | null,
    detail: string,
  ): void {
    this.unwritable.push({
      kind,
      scope: this.c.scope,
      before: before?.anchor ?? null,
      after: after?.anchor ?? null,
      part: null,
      detail,
    });
  }

  /** A table or a row added or removed is table structure, listed once with what holds it. */
  private structural(x: Item, side: "before" | "after"): boolean {
    if (x.cls !== "table" && x.cls !== "row") return false;
    const key = `${side}|${x.block.path.join(".")}`;
    const inside = [...this.gone].some((g) => key.startsWith(`${g}.`));
    this.gone.add(key);
    const what = `a ${x.cls === "row" ? "table row" : "table"} ${side === "before" ? "removed" : "added"}`;
    if (!inside)
      this.list("table_structure", side === "before" ? x : null, side === "after" ? x : null, what);
    return true;
  }

  private deleted(x: Item, why: string | null): Write | Problem {
    const para = paraOf(x);
    if (x.cls !== "text" || para === null)
      return problem(x.cls === "section" ? "section" : "object", `${x.block.kind} removed`);
    if (why !== null) return problem("table_structure", why);
    const n = this.c.a?.story.named;
    const p = deleteProblem(para, this.a.view.wdoc);
    if (p !== null || n === undefined) return p ?? problem("object", "no markup");
    return { k: "delete", a: x, para, last: endsContainer(n, para.at) };
  }

  private inserted(y: Item, place: Placement): Write | Problem {
    const para = paraOf(y);
    if (y.cls !== "text" || para === null)
      return problem(y.cls === "section" ? "section" : "object", `${y.block.kind} added`);
    if (place.k === "none") return problem(place.why, place.detail);
    const p = insertProblem(y, para, this.a, this.b);
    const nb = this.c.b?.story.named;
    if (p !== null || nb === undefined) return p ?? problem("object", "no markup");
    const na = this.c.a?.story.named;
    const like = likeOf(na, this.c.a?.items ?? [], y, place.at, nb);
    const likePara = like === null ? null : paraOf(like);
    if (na !== undefined && writtenFormat(na, likePara, y.text) !== formatOf(nb, para, false))
      this.list(
        "formatting",
        null,
        y,
        "the new block is written in the formatting of the block it follows",
      );
    return { k: "insert", b: y, place, text: y.text, like };
  }

  private rowGone(x: Item, partner: ReadonlyMap<number, unknown>): string | null {
    if (x.row < 0) return null;
    return partner.has(x.row) ? null : "its table row is removed";
  }

  run(): Classified {
    const c = this.c;
    if (c.a === null || c.b === null || c.scope === "cmt") return this.whole();
    c.steps.forEach((s, k) => this.step(s, k));
    this.containerEnds();
    return { unwritable: this.unwritable, writes: this.writes };
  }

  /** The last paragraph of a cell or a story keeps its mark, so it goes only with a paragraph written after it. */
  private containerEnds(): void {
    const followed = new Set(
      this.writes.flatMap((w) => (w.k === "insert" && w.place.k === "after" ? [w.place.at] : [])),
    );
    for (let i = this.writes.length - 1; i >= 0; i--) {
      const w = this.writes[i];
      if (w?.k !== "delete" || !w.last || followed.has(w.a)) continue;
      this.writes.splice(i, 1);
      this.list(
        "container_edge",
        w.a,
        null,
        "the last paragraph of its cell or story keeps its mark",
      );
    }
  }

  private whole(): Classified {
    const c = this.c;
    const kind: UnwritableKind = c.scope === "cmt" ? "comment" : "needs_part";
    const detail =
      c.scope === "cmt"
        ? "a comment"
        : c.a === null
          ? "a story the earlier version lacks"
          : "a story the later version lacks";
    for (const s of c.steps)
      if (s.change !== null)
        this.list(kind, s.k === "ins" ? null : s.a, s.k === "del" ? null : s.b, detail);
    return { unwritable: this.unwritable, writes: [] };
  }

  private take(result: Write | Problem, before: Item | null, after: Item | null): void {
    if ("k" in result) this.writes.push(result);
    else this.list(result.kind, before, after, result.detail);
  }

  private step(s: Step, k: number): void {
    if (s.k === "del") {
      if (!this.structural(s.a, "before"))
        this.take(this.deleted(s.a, this.rowGone(s.a, this.pairs.a)), s.a, null);
      return;
    }
    if (s.k === "ins") {
      if (!this.structural(s.b, "after"))
        this.take(this.inserted(s.b, placeAt(this.c, k, this.pairs.b)), null, s.b);
      return;
    }
    if (s.formatted)
      this.list(
        s.a.cls === "section" ? "section" : "formatting",
        s.a,
        s.b,
        "only properties differ",
      );
    if (s.change === null || s.change.kind === "formatted") return;
    if (s.a.cls !== "text") {
      this.list(
        s.a.cls === "section" ? "section" : "object",
        s.a,
        s.b,
        `${s.a.block.kind} changed`,
      );
      return;
    }
    const n = this.c.a?.story.named;
    if (s.change.kind === "changed" && s.diff !== null && n !== undefined) {
      this.take(replaceWrite(s.a, s.diff.regions, n, this.a.view.wdoc), s.a, s.b);
      return;
    }
    this.rewrite(s.a, s.b);
  }

  /** A rewritten block: its deletion and its insertion right after it, both written or neither. */
  private rewrite(x: Item, y: Item): void {
    const del = this.deleted(x, null);
    const ins = this.inserted(y, { k: "after", at: x });
    if ("k" in del && "k" in ins) this.writes.push(del, ins);
    else {
      const p = "kind" in del ? del : (ins as Problem);
      this.list(p.kind, x, y, p.detail);
    }
  }
}

export function classify(c: StoryCompare, a: Side, b: Side): Classified {
  return new Classifier(c, a, b).run();
}
