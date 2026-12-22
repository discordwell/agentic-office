// The redline's writes as the plans the batch writer takes (ops/write.ts): a replace's word regions, a deletion of
// a whole paragraph, and new paragraphs beside a block. The compare decided what each is; here each finds its block
// by `a`'s anchors and is refused where it would touch another author's pending change.
import type { CompareRefusal, PendingChange } from "@agentic-office/contracts";
import type { AnchorId, OpId, TurnStamp } from "@agentic-office/types";
import type { BoundDoc } from "../anchors/bind.ts";
import type { DeletePlan } from "../ops/delete.ts";
import type { InsertPlan, NewParagraph } from "../ops/insert.ts";
import type { Plan } from "../ops/plan.ts";
import { regionProblem } from "../ops/regions.ts";
import { ownBy, pendingChange, type Target } from "../ops/targets.ts";
import { present } from "../projection/present.ts";
import type { Piece, Revision, WDoc, WPara } from "../wml/index.ts";
import type { Compared } from "./compare.ts";
import type { Item } from "./sides.ts";
import type { Write } from "./writable.ts";

export type Planned =
  | { readonly ok: true; readonly plans: readonly Plan[] }
  | { readonly ok: false; readonly refusal: CompareRefusal };

class NoTarget extends Error {}

function targetOf(at: BoundDoc, x: Item): Target {
  const where = x.anchor === null ? undefined : at.at.get(x.anchor);
  const story = where === undefined ? undefined : at.stories[where.story];
  const block = story?.story.blocks[where?.block ?? -1];
  if (x.anchor === null || where === undefined || story === undefined || block === undefined)
    throw new NoTarget(
      `no block of the earlier version has the anchor of ${x.block.scope} block ${x.index}`,
    );
  return { anchor: x.anchor, story, index: where.block, block };
}

/** Every pending change a paragraph holds, with the text it covers: its mark's, and those of its pieces. */
function revisionsIn(para: WPara, wdoc: WDoc): { rev: Revision; text: string }[] {
  const out: { rev: Revision; text: string }[] = [];
  for (const r of [para.mark, para.markFormat]) if (r !== null) out.push({ rev: r, text: "" });
  const walk = (pieces: readonly Piece[]): void => {
    for (const p of pieces) {
      if (p.k === "mark") continue;
      if (p.k === "link" || p.k === "control") {
        walk(p.children);
        continue;
      }
      const text = present([p], wdoc).text;
      for (const rev of p.revs) out.push({ rev, text });
      if (p.k === "field") walk(p.result);
      else if (p.format !== null) out.push({ rev: p.format, text });
    }
  };
  walk(para.pieces);
  return out;
}

function foreign(para: WPara, wdoc: WDoc, stamp: TurnStamp): PendingChange | null {
  const own = ownBy(stamp);
  const theirs = revisionsIn(para, wdoc).find((x) => !own(x.rev));
  return theirs === undefined ? null : pendingChange(theirs.rev, theirs.text);
}

/** Where new paragraphs go: the element beside which they are written, and the anchor they follow. */
function position(
  t: Target,
  where: "after" | "before",
): { element: number; afterAnchor: AnchorId | null } {
  const s = t.block.source;
  const element =
    s.k === "tbl" ? s.table.at : s.k === "sdt" ? s.sdt.at : s.k === "p" ? (s.para.held?.at ?? s.para.at) : -1;
  if (element < 0)
    throw new NoTarget(`{${t.anchor}} is not a paragraph, a table or a block control`);
  return { element, afterAnchor: where === "after" ? t.anchor : null };
}

class Planner {
  readonly plans: Plan[] = [];
  private op = 0;

  private readonly at: BoundDoc;
  private readonly stamp: TurnStamp;

  constructor(at: BoundDoc, stamp: TurnStamp) {
    this.at = at;
    this.stamp = stamp;
  }

  private next(): OpId {
    this.op += 1;
    return this.op as OpId;
  }

  replace(w: Extract<Write, { k: "replace" }>): CompareRefusal | null {
    const target = targetOf(this.at, w.a);
    const problem = regionProblem(target, w.layout, w.regions, this.stamp);
    if (problem !== null)
      return problem.code === "overlaps_foreign_revision"
        ? { code: "overlaps_foreign_revision", anchor: problem.anchor, revision: problem.revision }
        : problem.code === "unsafe_revision_shape"
          ? {
              code: "unsafe_revision_shape",
              side: "before",
              scope: w.a.block.scope,
              anchor: problem.anchor,
              shape: problem.shape,
              detail: "inside the change",
            }
          : { code: "core_fault", id: `replace in {${target.anchor}}: ${problem.code}` };
    const op = this.next();
    this.plans.push({
      k: "replace",
      index: this.plans.length,
      op,
      target,
      para: w.para,
      layout: w.layout,
      regions: w.regions,
      folds: [],
      notes: [],
    });
    return null;
  }

  delete(w: Extract<Write, { k: "delete" }>): CompareRefusal | null {
    const target = targetOf(this.at, w.a);
    const theirs = foreign(w.para, this.at.view.wdoc, this.stamp);
    if (theirs !== null)
      return { code: "overlaps_foreign_revision", anchor: target.anchor, revision: theirs };
    const plan: DeletePlan = {
      k: "delete",
      index: this.plans.length,
      op: this.next(),
      targets: [{ target, para: w.para, text: w.a.text, last: null }],
    };
    this.plans.push(plan);
    return null;
  }

  /** Consecutive insertions at one place are one plan, so their paragraphs keep their order. */
  insert(w: Extract<Write, { k: "insert" }>): CompareRefusal | null {
    const block: NewParagraph = {
      text: w.text,
      like: w.like?.block.source.k === "p" ? w.like.block.source.para : null,
      likeAnchor: w.like?.anchor ?? null,
    };
    const last = this.plans.at(-1);
    const target = targetOf(this.at, w.place.at);
    if (last?.k === "insert" && last.target.anchor === target.anchor && last.where === w.place.k) {
      this.plans[this.plans.length - 1] = { ...last, blocks: [...last.blocks, block] };
      return null;
    }
    const { element, afterAnchor } = position(target, w.place.k);
    const plan: InsertPlan = {
      k: "insert",
      index: this.plans.length,
      op: this.next(),
      target,
      where: w.place.k,
      part: target.story.story.part,
      element,
      blocks: [block],
      afterAnchor,
      notes: [],
    };
    this.plans.push(plan);
    return null;
  }
}

/** The plans of every write, or the refusal of the first that touches another author's pending change. */
export function plansOf(compared: Compared, at: BoundDoc, stamp: TurnStamp): Planned {
  const p = new Planner(at, stamp);
  try {
    for (const w of compared.writes.flat()) {
      const refusal =
        w.k === "replace" ? p.replace(w) : w.k === "delete" ? p.delete(w) : p.insert(w);
      if (refusal !== null) return { ok: false, refusal };
    }
  } catch (error) {
    if (error instanceof NoTarget)
      return { ok: false, refusal: { code: "core_fault", id: error.message } };
    throw error;
  }
  return { ok: true, plans: p.plans };
}
