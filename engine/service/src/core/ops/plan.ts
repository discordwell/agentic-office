// A batch resolved against one draft: every operation planned or the first refusal, then the batch's own rules.
// Operations are resolved against the draft the batch applies to, not one after another, so each names what the
// model read; two that touch one span, or a block one deletes and another edits, are refused with batch_overlap.
import type { ApplyContext, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, DocOp, OpId } from "@agentic-office/types";
import { resolveComment, type CommentPlan } from "../comments/resolve.ts";
import { resolveContents, type ContentsPlan } from "./contents.ts";
import { constructClash, resolveConstruct, type ConstructPlan } from "../constructs/index.ts";
import type { Region } from "./diff.ts";
import { resolveDelete, wholeOf, type DeletePlan, type DeleteTarget } from "./delete.ts";
import { rechained } from "./drop.ts";
import { resolveTableFormat, type TableFormatPlan } from "./table-format.ts";
import { resolveSection, type SectionPlan } from "./section.ts";
import { sectionTables } from "./section-tables.ts";
import { resolveInsert, type InsertPlan } from "./insert.ts";
import { resolveFormat } from "./format.ts";
import { listsApart } from "./new-lists.ts";
import type { FormatPlan } from "./format-plan.ts";
import { resolveReplace, type ReplacePlan } from "./replace.ts";
import { tableClash, tableTouches } from "./table-clash.ts";
import type { TableInsertPlan } from "./table-insert.ts";
import { tableBeside } from "./table-look.ts";
import type { Context } from "./targets.ts";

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
  | ContentsPlan;
export interface Numbered {
  readonly op: DocOp;
  readonly id: OpId;
}
export type Planned =
  | { readonly ok: true; readonly plans: readonly Plan[] }
  | { readonly ok: false; readonly reason: RefusalReason; readonly index: number | null };

/** The most operations one call may send (OpBatch). */
export const MAX_OPS = 100;

function overlapping(a: Region, b: Region): boolean {
  if (a.from === a.to && b.from === b.to) return a.from === b.from;
  return a.from < b.to && b.from < a.to;
}

/** The blocks a construct writes in: its words' block, or each slot's. Entries and properties are in no block. */
function constructTouches(p: ConstructPlan): AnchorId[] {
  if (p.k === "wrap" || p.k === "note" || p.k === "bookmark") return [p.words.target.anchor];
  if (p.k === "fill") return p.items.map((i) => i.target.anchor);
  if (p.k === "check" || p.k === "equation") return [p.target.anchor];
  return [];
}

export const isConstruct = (p: Plan): p is ConstructPlan =>
  ["wrap", "bookmark", "note", "fill", "entry", "check", "equation", "properties"].includes(p.k);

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
      const key = `${i.target.anchor}|${i.k === "merge" ? i.slot.field.at : i.k === "inline" ? i.slot.control.at : i.slot.sdt.at}`;
      const prior = filled.get(key);
      if (prior !== undefined)
        return { code: "batch_overlap", first: prior, second: p.index, anchor: i.target.anchor };
      filled.set(key, p.index);
    }
  }
  return constructClash(plans.filter(isConstruct));
}

/** The first pair of operations that touch one span or one deleted block. */
function overlap(plans: readonly Plan[]): RefusalReason | null {
  const constructs = constructOverlap(plans);
  if (constructs !== null) return constructs;
  const seen = new Map<
    AnchorId,
    { index: number; regions: readonly Region[] | null; table?: number }
  >();
  for (const p of plans) {
    // A replacement that joins or splits paragraphs takes its blocks whole.
    const whole = p.k === "replace" && (p.joined !== undefined || p.paragraphs !== undefined);
    const touches: { anchor: AnchorId; regions: readonly Region[] | null; table?: number }[] =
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
            ? [{ anchor: p.anchor, regions: null, table: p.table }]
            : p.k === "section"
              ? [{ anchor: p.anchor, regions: null }]
              : [];
    for (const t of touches) {
      const prior = seen.get(t.anchor);
      // Two tables one content control holds, refit under its anchor (section-tables.ts), are two places.
      const apart = prior?.table !== undefined && t.table !== undefined && prior.table !== t.table;
      const clash =
        prior !== undefined &&
        !apart &&
        (prior.regions === null ||
          t.regions === null ||
          prior.regions.some((a) => t.regions?.some((b) => overlapping(a, b))));
      if (clash)
        return { code: "batch_overlap", first: prior.index, second: p.index, anchor: t.anchor };
      seen.set(t.anchor, {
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
      if (p.declared.what !== f.declared.what) return false;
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

/**
 * A deleted paragraph that ends its container is emptied, unless a paragraph goes after it, a new table's "split" one
 * too (table-look.ts), or it goes `whole`.
 */
function endsAlone(plans: readonly Plan[], whole: (t: DeleteTarget) => boolean): Planned {
  const out: Plan[] = [];
  for (const p of plans) {
    if (p.k !== "delete") {
      out.push(p);
      continue;
    }
    const targets: DeleteTarget[] = [];
    const emptied: Plan[] = [];
    for (const t of p.targets) {
      const followed = plans.some(
        (q) =>
          (q.k === "insert" || (q.k === "table" && q.gap === "split")) &&
          q.where === "after" &&
          q.target.anchor === t.target.anchor,
      );
      if (!followed && whole(t)) targets.push({ ...t, whole: true });
      else if (t.last === null || followed) {
        const kept = t.last?.kept ?? null;
        if (kept !== null) return { ok: false, reason: kept, index: p.index };
        targets.push(t);
      } else if (!t.last.empty.ok)
        return { ok: false, reason: t.last.empty.reason, index: p.index };
      else if (t.last.empty.value !== null) emptied.push(t.last.empty.value);
    }
    if (targets.length + emptied.length + (p.tables?.length ?? 0) === 0)
      return {
        ok: false,
        reason: { code: "no_change", index: p.index, why: "already_empty" },
        index: p.index,
      };
    out.push({ ...p, targets }, ...emptied);
  }
  return { ok: true, plans: out };
}

/**
 * A new table beside a table the same batch deletes needs no paragraph between them when changes are direct: the old
 * one goes (a table replaced in its place). Tracked, the deleted table stays, and Word needs one.
 */
function gapless(c: Context, plans: readonly Plan[], ctx: ApplyContext): Plan[] {
  if (ctx.mode !== "direct") return [...plans];
  const gone = new Set(
    plans.flatMap((p) =>
      p.k === "delete"
        ? (p.tables ?? []).flatMap((d) =>
            d.k === "rows" && d.whole && d.t.target.block.source.k === "tbl"
              ? [d.t.target.block.source.table.at]
              : [],
          )
        : [],
    ),
  );
  return plans.map((p) =>
    p.k === "table" &&
    (p.gap === "lead" || p.gap === "split") &&
    gone.has(tableBeside(c, p.target, p.element, p.where))
      ? { ...p, gap: "none" as const }
      : p,
  );
}

/**
 * A new table needs no empty paragraph of its own where a paragraph insert of the batch at its place stands there:
 * inserts at one place follow each other (anchors/inherit.ts), so a later one follows the table and an earlier one
 * parts it from the table before it. Written with the gap, a later insert landed after the gap paragraph while the
 * anchors put it before, and the save failed on every line of a new file's first save. Only the last insert after a
 * container's last paragraph keeps its mark (Reject left an empty paragraph).
 */
function sharedGaps(plans: readonly Plan[]): Plan[] {
  return plans.map((p, k) => {
    if (p.k === "insert") {
      const later = (q: Plan): boolean =>
        (q.k === "insert" || q.k === "table") &&
        q.where === "after" &&
        q.target.anchor === p.target.anchor;
      return p.where === "after" && plans.slice(k + 1).some(later) ? { ...p, ends: false } : p;
    }
    if (p.k !== "table" || p.gap === "none") return p;
    const text = (q: Plan): boolean =>
      q.k === "insert" && q.where === p.where && q.target.anchor === p.target.anchor;
    const around = p.gap === "lead" ? plans.slice(0, k) : plans.slice(k + 1);
    return around.some(text) ? { ...p, gap: "none" as const } : p;
  });
}

const COMMENT_OPS = new Set<DocOp["op"]>([
  "add_comment",
  "reply_comment",
  "resolve_comment",
  "delete_comment",
]);

/**
 * Comment writes go in a call of their own: they place markers in runs a text edit would rewrite. So does a table of
 * contents' update, which reads the headings as the batches before it left them.
 */
function mixed(ops: readonly Numbered[]): RefusalReason | null {
  if (ops.length > 1 && ops.some((n) => n.op.op === "update_toc"))
    return {
      code: "invalid_input",
      issues: [
        {
          path: "ops",
          problem: "update_toc beside other operations",
          expected: "update_toc alone in its batch",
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
      return resolveComment(c, op, index, id);
    case "set_style":
    case "set_list":
    case "format_runs":
    case "set_paragraph":
      return resolveFormat(c, op, index, id);
    case "set_table":
      return resolveTableFormat(c, op, index, id);
    case "fill_slot":
    case "insert_note":
    case "set_link":
    case "set_control":
    case "add_bookmark":
    case "set_custom_xml":
    case "set_check":
    case "set_equation":
    case "set_properties":
      return resolveConstruct(c, op, index, id, tracked);
  }
}

export function planBatch(c: Context, ops: readonly Numbered[], ctx: ApplyContext): Planned {
  if (ops.length === 0)
    return { ok: false, reason: { code: "no_change", index: 0, why: "empty_batch" }, index: null };
  if (ops.length > MAX_OPS)
    return {
      ok: false,
      reason: { code: "limit_exceeded", limit: "ops_per_call", max: MAX_OPS, got: ops.length },
      index: null,
    };
  const both = mixed(ops);
  if (both !== null) return { ok: false, reason: both, index: null };
  const resolved: Plan[] = [];
  const batch = { ...c, batch: ops.map((n) => n.op) };
  for (const [index, n] of ops.entries()) {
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
  const carried = carriedOn(c, plans, ctx);
  if (!carried.ok) return carried;
  const whole = wholeOf(
    c,
    ctx,
    carried.plans.filter((p): p is DeletePlan => p.k === "delete"),
  );
  return endsAlone(sharedGaps(gapless(c, carried.plans, ctx)), whole);
}

/**
 * A deleted break's header and footer references pass each later break the batch deletes too (drop.ts). Tracked, a
 * break that has to pass them on is refused: Word tracks no change of a section's header references.
 */
function carriedOn(c: Context, plans: readonly Plan[], ctx: ApplyContext): Planned {
  for (const p of plans)
    for (const t of p.k === "delete" && ctx.mode === "tracked" ? p.targets : [])
      if (t.carry !== undefined)
        return {
          ok: false,
          reason: { code: "protected_part", anchor: t.target.anchor, part: "header" },
          index: p.index,
        };
  const gone = new Set(
    plans.flatMap((p) =>
      p.k === "delete"
        ? p.targets.flatMap((t) => (t.target.block.source.k === "sect" ? [t.para.sect] : []))
        : [],
    ),
  );
  if (gone.size < 2) return { ok: true, plans: [...plans] };
  const moved = plans.map((p) =>
    p.k !== "delete"
      ? p
      : {
          ...p,
          targets: p.targets.map((t) =>
            t.carry === undefined ? t : { ...t, carry: rechained(c, t.carry, gone) },
          ),
        },
  );
  return { ok: true, plans: moved };
}
