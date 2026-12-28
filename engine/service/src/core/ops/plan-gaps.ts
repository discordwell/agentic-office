// The empty paragraphs a batch's new tables and deletions leave beside them: a table's own gap paragraph, shared
// with a paragraph or a table of the batch at its place, dropped beside a table the batch deletes, and the paragraph
// a deletion empties where nothing follows it in its container, which leaves the list it was an item of.
import type { ApplyContext, ReceiptNote } from "@agentic-office/contracts";
import type { DeleteTarget } from "./delete.ts";
import { lastTakes, samePlace } from "./held-break.ts";
import type { Plan, Planned } from "./plan.ts";
import { tableBeside } from "./table-look.ts";
import type { Context } from "./targets.ts";

/** The batch's plans with each new table's gap and each deletion's last paragraph settled. */
export const placedGaps = (
  c: Context,
  plans: readonly Plan[],
  ctx: ApplyContext,
  whole: (t: DeleteTarget) => boolean,
): Planned => {
  const ended = endsAlone(lastTakes(sharedGaps(gapless(c, plans, ctx))), whole);
  return ended.ok ? { ok: true, plans: markedAlong(ended.plans) } : ended;
};

/** The batch's plans, each paragraph it moves from a place that goes whole put in with the markers it held there. */
function markedAlong(plans: readonly Plan[]): readonly Plan[] {
  const at = (part: string, p: number): string => `${part}|${p}`;
  const whole = new Set(
    plans.flatMap((p) =>
      p.k !== "delete"
        ? []
        : p.targets.flatMap((t) =>
            t.whole === true ? [at(t.target.story.story.part, t.para.at)] : [],
          ),
    ),
  );
  return plans.map((p) =>
    p.k !== "insert"
      ? p
      : {
          ...p,
          blocks: p.blocks.map((b) =>
            b.runs === "own" && b.like !== null && whole.has(at(p.part, b.like.at))
              ? { ...b, runs: "marked" as const }
              : b,
          ),
        },
  );
}

/** Whether a deletion takes all that stands between two tables that stay, and nothing of the batch goes there. */
function joinsTables(plans: readonly Plan[], { target, between }: DeleteTarget): boolean {
  if (between === undefined) return false;
  const { part } = target.story.story;
  const deletes = plans.flatMap((p) => (p.k === "delete" ? [p] : []));
  const gone = new Set(deletes.flatMap((p) => p.targets.flatMap((x) => (x.target.story.story.part === part ? [x.para.at] : []))));
  const dropped = deletes.some((p) => p.tables?.some((d) => d.k === "rows" && d.whole && d.t.target.story.story.part === part && between.tables.includes(d.t.grid.w.at)));
  const put = plans.some((p) => {
    if ((p.k !== "insert" && p.k !== "table" && p.k !== "tablemove") || p.part !== part) return false;
    return between.run.includes(p.element) || p.element === between.tables[p.where === "after" ? 0 : 1];
  });
  return !dropped && !put && between.run.every((x) => gone.has(x));
}

/**
 * A deleted paragraph that ends its container is emptied, unless a paragraph goes after it, a new table's "split" one
 * too (table-look.ts), or it goes `whole`; and so is the last one between two tables, which Word would join.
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
    const notes: ReceiptNote[] = [];
    for (const t of p.targets) {
      const parts = t.keeps ?? (joinsTables(plans, t) ? t.between?.empty : undefined);
      if (parts?.empty.ok === true) {
        const edits = [parts.empty.value, parts.unlisted].filter((x) => x !== null);
        emptied.push(...edits);
        if (edits.length === 0 && t.keeps === undefined) notes.push({ note: "paragraph_emptied", anchor: t.target.anchor, between: true });
        continue;
      }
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
      else
        emptied.push(...[t.last.empty.value, t.last.unlisted].filter((x) => x !== null));
    }
    if (targets.length + emptied.length + (p.tables?.length ?? 0) === 0)
      return {
        ok: false,
        reason: { code: "no_change", index: p.index, why: "already_empty" },
        index: p.index,
      };
    out.push({ ...p, targets, ...(notes.length === 0 ? {} : { notes: [...(p.notes ?? []), ...notes] }) }, ...emptied);
  }
  return { ok: true, plans: out };
}

/**
 * A new table put at a paragraph beside a table that goes needs no paragraph between them when changes are direct: one
 * the batch deletes, or the one it replaces, which a later batch deletes where the new one's cells copy paragraphs of
 * it. Tracked, the deleted table stays, and Word needs one.
 */
function gapless(c: Context, plans: readonly Plan[], ctx: ApplyContext): Plan[] {
  if (ctx.mode !== "direct") return [...plans];
  const gone = new Set(
    plans.flatMap((p) => {
      if (p.k === "table") return p.replaces === undefined ? [] : [p.replaces];
      const tables = p.k === "delete" ? (p.tables ?? []) : [];
      return tables.flatMap((d) =>
        d.k === "rows" && d.whole && d.t.target.block.source.k === "tbl"
          ? [d.t.target.block.source.table.at]
          : [],
      );
    }),
  );
  return plans.map((p) =>
    p.k === "table" &&
    p.gap !== "none" &&
    p.target.block.source.k !== "tbl" &&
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
      const later = plans.slice(k + 1).some((q) => samePlace(p, q));
      return p.where === "after" && later ? { ...p, ends: false } : p;
    }
    if (p.k !== "table" || p.gap === "none") return p;
    const text = (q: Plan): boolean => q.k === "insert" && samePlace(p, q);
    // A later new table there that asks for a paragraph before it is parted from this one by that paragraph.
    const parted = (q: Plan): boolean =>
      q.k === "table" &&
      samePlace(p, q) &&
      (q.apart === "before" || q.apart === "both");
    const around = p.gap === "lead" ? plans.slice(0, k) : plans.slice(k + 1);
    const shared = around.some(text) || (p.gap === "split" && plans.slice(k + 1).some(parted));
    return shared ? { ...p, gap: "none" as const } : p;
  });
}
