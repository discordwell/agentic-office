// A batch resolved against one draft: every operation planned or the first refusal, then the batch's own rules.
// Operations are resolved against the draft the batch applies to, not one after another, so each names what the
// model read; two that touch one span, or a block one deletes and another edits, are refused with batch_overlap.
import { DOC_MAX_OPS, opIssues, type ApplyContext, type RefusalReason } from "@agentic-office/contracts";
import { COMMENT_OPS, type AnchorId, type DocOp, type OpId } from "@agentic-office/types";
import { resolveComment, type CommentPlan } from "../comments/resolve.ts";
import { resolveContents, type ContentsPlan } from "./contents.ts";
import {
  constructClash,
  filledAt,
  resolveConstruct,
  type ConstructPlan,
} from "../constructs/index.ts";
import type { Region } from "./diff.ts";
import { resolveDelete, wholeOf, type DeletePlan } from "./delete.ts";
import { resolveTableFormat, type TableFormatPlan } from "./table-format.ts";
import { resolveSection, type SectionPlan } from "./section.ts";
import { sectionTables } from "./section-tables.ts";
import { resolveInsert, type InsertPlan } from "./insert.ts";
import { resolveFormat } from "./format.ts";
import { resolveItem, type ItemPlan } from "./item.ts";
import { listsApart } from "./new-lists.ts";
import { tiedOnce } from "../fields/resolve.ts";
import { placedGaps } from "./plan-gaps.ts";
import type { FormatPlan } from "./format-plan.ts";
import { resolveReplace, type ReplacePlan } from "./replace.ts";
import { tableClash, tableTouches } from "./table-clash.ts";
import type { TableInsertPlan } from "./table-insert.ts";
import { ownBy, type Context } from "./targets.ts";

export type Plan =
  | ReplacePlan
  | InsertPlan
  | DeletePlan
  | CommentPlan
  | FormatPlan
  | TableInsertPlan
  | TableFormatPlan
  | ConstructPlan
  | SectionPlan
  | ContentsPlan
  | ItemPlan;
export interface Numbered {
  readonly op: DocOp;
  readonly id: OpId;
}
export type Planned =
  | { readonly ok: true; readonly plans: readonly Plan[] }
  | { readonly ok: false; readonly reason: RefusalReason; readonly index: number | null };

/** Where a write stands in its block: characters of its text, or the elements of a table's cells. */
type Stretch = Pick<Region, "from" | "to">;

function overlapping(a: Stretch, b: Stretch): boolean {
  if (a.from === a.to && b.from === b.to) return a.from === b.from;
  return a.from < b.to && b.from < a.to;
}

/** The blocks a construct writes in: its words' block, or each slot's. Entries, properties and styles are in no block. */
function constructTouches(p: ConstructPlan): AnchorId[] {
  if (p.k === "wrap" || p.k === "note" || p.k === "bookmark") return [p.words.target.anchor];
  if (p.k === "fill") return p.items.map((i) => i.target.anchor);
  if (p.k === "field") return p.filled.flatMap((f) => f.items.map((i) => i.target.anchor));
  return p.k === "entry" || p.k === "properties" || p.k === "style" ? [] : [p.target.anchor];
}

/** Every construct plan's kind: one left out would be resolved, and written by nothing. */
const CONSTRUCTS: { readonly [K in ConstructPlan["k"]]: true } = {
  wrap: true,
  bookmark: true,
  note: true,
  fill: true,
  field: true,
  entry: true,
  check: true,
  alt: true,
  picture: true,
  style: true,
  chart: true,
  equation: true,
  ref: true,
  box: true,
  properties: true,
};
export const isConstruct = (p: Plan): p is ConstructPlan => p.k in CONSTRUCTS;

/**
 * A construct and a text edit or a deletion in one block, or two fills of one slot: the runs would be written twice.
 * Then two constructs of one block that cannot be written together (constructs/clash.ts).
 */
function constructOverlap(plans: readonly Plan[]): RefusalReason | null {
  const text = new Map<AnchorId, number>();
  for (const p of plans) {
    if (p.k === "replace") text.set(p.target.anchor, p.index);
    if (p.k === "delete") for (const t of p.targets) text.set(t.target.anchor, p.index);
  }
  const filled = new Map<string, number>();
  for (const p of plans) {
    if (!isConstruct(p)) continue;
    for (const anchor of constructTouches(p)) {
      const prior = text.get(anchor);
      if (prior !== undefined)
        return {
          code: "batch_overlap",
          first: Math.min(prior, p.index),
          second: Math.max(prior, p.index),
          anchor,
        };
    }
    if (p.k !== "fill") continue;
    for (const i of p.items) {
      const key = `${i.target.anchor}|${filledAt(i)}`;
      const prior = filled.get(key);
      if (prior !== undefined)
        return { code: "batch_overlap", first: prior, second: p.index, anchor: i.target.anchor };
      filled.set(key, p.index);
    }
  }
  return constructClash(plans.filter(isConstruct));
}

/** The cells a format of a table's cells alone writes, each its own place; null for one that writes the table's look. */
function cellRegions(p: TableFormatPlan): readonly Stretch[] | null {
  const more = p.tblPr !== null || p.grid !== null || p.rows.length + p.exceptions.length > 0;
  const spans = (p.spans ?? []).flatMap((s) => [s.cell, ...s.gone].map((x) => ({ cell: x.w.at })));
  return more ? null : [...p.cells, ...spans].map((c) => ({ from: c.cell, to: c.cell + 1 }));
}

/** The first pair of operations that touch one span or one deleted block. */
function overlap(plans: readonly Plan[]): RefusalReason | null {
  const constructs = constructOverlap(plans);
  if (constructs !== null) return constructs;
  const seen = new Map<
    string,
    { index: number; regions: readonly Stretch[] | null; table?: number }
  >();
  for (const p of plans) {
    // A replacement that joins or splits paragraphs takes its blocks whole.
    const whole = p.k === "replace" && (p.joined !== undefined || p.paragraphs !== undefined);
    // The section after a break is touched apart from the break its operation names.
    const at = (anchor: AnchorId): string =>
      p.k === "section" && p.after ? `after ${anchor}` : anchor;
    const touches: { anchor: AnchorId; regions: readonly Stretch[] | null; table?: number }[] =
      p.k === "replace"
        ? [
            { anchor: p.target.anchor, regions: whole ? null : p.regions },
            ...(p.joined === undefined ? [] : [{ anchor: p.joined.target.anchor, regions: null }]),
          ]
        : p.k === "delete"
          ? [
              ...p.targets.map((t) => ({ anchor: t.target.anchor, regions: null })),
              ...tableTouches(p),
            ]
          : p.k === "tablefmt"
            ? p.touches.map((anchor) => ({ anchor, regions: cellRegions(p), table: p.table }))
            : p.k === "section" || p.k === "item"
              ? [{ anchor: p.k === "item" ? p.target.anchor : p.anchor, regions: null }]
              : [];
    for (const t of touches) {
      const prior = seen.get(at(t.anchor));
      // Two tables one content control holds, refit under its anchor (section-tables.ts), are two places.
      const apart = prior?.table !== undefined && t.table !== undefined && prior.table !== t.table;
      // A table a set_section refits is written with the section, under its op, even where the section's anchor
      // names that table, as for a new file's first table that replaces its only paragraph.
      const own = p.k === "tablefmt" && prior?.index === p.index;
      const clash =
        prior !== undefined &&
        !apart &&
        !own &&
        (prior.regions === null ||
          t.regions === null ||
          prior.regions.some((a) => t.regions?.some((b) => overlapping(a, b))));
      if (clash)
        return { code: "batch_overlap", first: prior.index, second: p.index, anchor: t.anchor };
      seen.set(at(t.anchor), {
        index: p.index,
        regions: prior === undefined ? t.regions : [...(prior.regions ?? []), ...(t.regions ?? [])],
        ...(t.table === undefined ? {} : { table: t.table }),
      });
    }
  }
  return null;
}

/**
 * A format beside another write on its block: a text change or a deletion of it, an insertion beside it when the
 * format changes its properties, a construct write in it, two formats of one kind, or two run formats whose spans
 * meet. Each goes in its own call.
 */
function formatOverlap(plans: readonly Plan[]): RefusalReason | null {
  const formats = plans.filter((p): p is FormatPlan => p.k === "format");
  for (const f of formats) {
    const a = f.target.anchor;
    const other = plans.find((p) => {
      if (p === f) return false;
      if (p.k === "replace") return p.target.anchor === a;
      if (p.k === "delete")
        return [...p.targets.map((t) => t.target), ...tableTouches(p)].some((t) => t.anchor === a);
      if (p.k === "insert") return f.paragraph !== null && p.target.anchor === a;
      if (isConstruct(p)) return constructTouches(p).includes(a);
      if (p.k !== "format" || p.target.anchor !== a) return false;
      // A mark's look is in its paragraph's properties, which any other format of the paragraph writes whole.
      if (p.mark !== null || f.mark !== null) return true;
      if (p.declared.what !== f.declared.what) return false;
      // A style changed by its name is no part of the block it stands on.
      const [named, beside] = [f, p].map((x) => x.declared.paragraph?.ofStyle);
      if (named !== undefined || beside !== undefined) return named === beside;
      const x = f.runs;
      const y = p.runs;
      return x === null || y === null || (x.from < y.to && y.from < x.to);
    });
    if (other !== undefined)
      return {
        code: "batch_overlap",
        first: Math.min(f.index, other.index),
        second: Math.max(f.index, other.index),
        anchor: a,
      };
  }
  return null;
}

/** Whether an operation writes a list of the headings or captions, new or brought up to date. */
const lists = ({ op }: Numbered): boolean => op.op === "update_toc" || (op.op === "insert_blocks" && op.blocks.some((b) => b.contents !== undefined));

/**
 * Comment writes go in a call of their own: they place markers in runs a text edit would rewrite. So does a list of
 * contents, new or updated, which reads the headings as the batches before it left them.
 */
function mixed(ops: readonly Numbered[]): RefusalReason | null {
  if (ops.length > 1 && ops.some(lists))
    return {
      code: "invalid_input",
      issues: [
        {
          path: "ops",
          problem: "a list of contents beside other operations",
          expected: "update_toc, or an insert of a list, alone in its batch",
          didYouMean: null,
        },
      ],
    };
  const comments = ops.filter((n) => COMMENT_OPS.has(n.op.op)).length;
  if (comments === 0 || comments === ops.length) return null;
  return {
    code: "invalid_input",
    issues: [
      {
        path: "ops",
        problem: "comment writes and text changes in one batch",
        expected: "doc.comment for comments, in a call of its own",
        didYouMean: null,
      },
    ],
  };
}

function resolveOne(c: Context, n: Numbered, index: number, ctx: ApplyContext) {
  const { op, id } = n;
  if (op.op === "replace_text") return resolveReplace(c, op, index, id, ctx.displaced);
  if (op.op === "insert_blocks") return resolveInsert(c, op, index, id);
  if (op.op === "delete_blocks") return resolveDelete(c, op, index, id);
  if (op.op === "set_section") return resolveSection(c, op, index, id, ctx.mode === "tracked");
  if (op.op === "update_toc") return resolveContents(c, op, index, id);
  if (op.op === "revert_ops" || op.op === "review_revisions") return null;
  return resolveWrite(c, op, index, id, ctx.mode === "tracked");
}

type Routed =
  | "replace_text"
  | "insert_blocks"
  | "delete_blocks"
  | "revert_ops"
  | "review_revisions"
  | "set_section"
  | "update_toc";

/** A comment, format or construct operation resolved. */
function resolveWrite(
  c: Context,
  op: Exclude<DocOp, { op: Routed }>,
  index: number,
  id: OpId,
  tracked: boolean,
) {
  switch (op.op) {
    case "add_comment":
    case "reply_comment":
    case "resolve_comment":
    case "delete_comment":
    case "reword_comment":
      return resolveComment(c, op, index, id);
    case "set_style":
    case "set_list":
    case "format_runs":
    case "set_paragraph":
      return resolveFormat(c, op, index, id);
    case "set_table":
      return resolveTableFormat(c, op, index, id);
    case "repeat_item":
      return resolveItem(c, op, index, id);
    case "fill_slot":
    case "fill_place":
    case "set_field":
    case "insert_note":
    case "set_link":
    case "set_control":
    case "add_bookmark":
    case "set_custom_xml":
    case "set_check":
    case "set_alt":
    case "set_picture":
    case "make_style":
    case "set_chart":
    case "set_equation":
    case "set_ref":
    case "set_box":
    case "set_properties":
      return resolveConstruct(c, op, index, id, tracked);
  }
}

export function planBatch(c: Context, ops: readonly Numbered[], ctx: ApplyContext): Planned {
  if (ops.length === 0)
    return { ok: false, reason: { code: "no_change", index: 0, why: "empty_batch" }, index: null };
  if (ops.length > DOC_MAX_OPS)
    return {
      ok: false,
      reason: { code: "limit_exceeded", limit: "ops_per_call", max: DOC_MAX_OPS, got: ops.length },
      index: null,
    };
  const both = mixed(ops);
  if (both !== null) return { ok: false, reason: both, index: null };
  const resolved: Plan[] = [];
  const batch = { ...c, batch: ops.map((n) => n.op), tracked: ctx.mode === "tracked" };
  for (const [index, n] of ops.entries()) {
    const issues = opIssues(n.op, index);
    if (issues.length > 0) return { ok: false, reason: { code: "invalid_input", issues }, index };
    const r = resolveOne(batch, n, index, ctx);
    if (r === null)
      return {
        ok: false,
        reason: {
          code: "invalid_input",
          issues: [
            {
              path: `ops[${index}].op`,
              problem: "revert_ops is applied by replaying the proposal",
              expected: "an op that writes the draft",
              didYouMean: null,
            },
          ],
        },
        index,
      };
    if (!r.ok) return { ok: false, reason: r.reason, index };
    resolved.push(r.value);
  }
  const plans = listsApart([...resolved, ...sectionTables(c, resolved)]);
  const clash = overlap(plans) ?? formatOverlap(plans) ?? tableClash(plans);
  if (clash !== null)
    return {
      ok: false,
      reason: clash,
      index: clash.code === "batch_overlap" ? clash.second : null,
    };
  const untracked = untrackedCarry(plans, ctx);
  if (untracked !== null) return untracked;
  const whole = wholeOf(
    batch,
    ctx,
    plans.filter((p): p is DeletePlan => p.k === "delete"),
  );
  const once = tiedOnce(plans);
  return once.ok ? placedGaps(c, once.plans, ctx, whole) : once;
}

/** A break the turn itself put in and nobody has accepted: a tracked deletion takes it out whole, as Reject does. */
const ownBreak = (t: DeletePlan["targets"][number], ctx: ApplyContext): boolean =>
  t.para.pieces.length === 0 && t.para.mark?.kind === "ins" && ownBy(ctx.stamp)(t.para.mark);

/**
 * Tracked, a deleted break that has to pass its header and footer references on (carry.ts) is refused, but the turn's
 * own: Word tracks no change of a section's header references.
 */
function untrackedCarry(plans: readonly Plan[], ctx: ApplyContext): Extract<Planned, { ok: false }> | null {
  for (const p of plans)
    for (const t of p.k === "delete" && ctx.mode === "tracked" ? p.targets : [])
      if (t.carry !== undefined && !ownBreak(t, ctx))
        return {
          ok: false,
          reason: { code: "protected_part", anchor: t.target.anchor, part: "tracked_break" },
          index: p.index,
        };
  return null;
}
