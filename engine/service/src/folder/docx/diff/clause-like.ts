// The item of the document that a new clause typed with its number (outline.ts) looks like. Its number says which list it
// joins, and that list may have no line of its level yet, as a new appendix's has none; the clause then looks as the
// document's clauses do. Best is an item of that very list at that level, which it copies whole; then one written as the
// line is, at the same indent with the same tag; then one whose number has as many parts. The nearest above goes first.
import type { TextBlock } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { clauseNumber } from "../../../core/styles/typed-numbers.ts";
import { tagOf } from "./block.ts";
import { outward } from "./item-lines.ts";
import { likeOf } from "./like.ts";
import { kindOfLabel } from "./lists.ts";
import type { Entry, OutlinePlan, Seq } from "./seq.ts";

export interface ClauseLike {
  readonly anchor: AnchorId;
  /** The item stands in the clause's list at its level, so a copy of it is in place. */
  readonly inPlace: boolean;
}

/** A numbered item of the body with words, and its line's tag; null for any other line. */
function itemOf(e: Entry | undefined): { readonly block: TextBlock; readonly tag: string | null } | null {
  const b = e?.base?.block;
  if (b?.kind !== "list_item" || b.inCell !== null || b.text.trim() === "") return null;
  if (e?.base?.line.kind !== "block" || kindOfLabel(b.list?.label ?? null) !== "number") return null;
  return { block: b, tag: tagOf(e.base.line.meta) };
}

/** The list of the document a clause's plan joins; null for a new one. */
function listOf(seq: Seq, plan: OutlinePlan): number | null {
  const line = "joinNew" in plan ? seq.entries[plan.joinNew]?.line : undefined;
  const anchor =
    "join" in plan
      ? plan.join
      : "joinNew" in plan && line?.kind === "block"
        ? likeOf(seq.entries, plan.joinNew, line)
        : null;
  const b = seq.entries.find((e) => anchor !== null && e.base?.anchor === anchor)?.base?.block;
  return b !== undefined && "list" in b ? (b.list?.listId ?? null) : null;
}

/** The item the clause line `k` looks like, of style `tag` where its line names one; null with none. */
export function clauseLike(seq: Seq, k: number, tag: string | null): ClauseLike | null {
  const e = seq.entries[k];
  if (e?.outline === undefined) return null;
  const { plan, level, form, typed } = e.outline;
  const items = [...outward(seq.entries.length, k, false)].flatMap((j) => {
    const item = itemOf(seq.entries[j]);
    return item !== null && (tag === null || item.block.style.toLowerCase() === tag.toLowerCase()) ? [item] : [];
  });
  const list = listOf(seq, plan);
  const at = (x: (typeof items)[number]): number => (x.block.list?.level ?? 0) + 1;
  const own = items.find((x) => list !== null && x.block.list?.listId === list && at(x) === level);
  if (own !== undefined) return { anchor: own.block.anchor, inPlace: true };
  const parts = (label: string): number => clauseNumber(label)?.parts.length ?? 0;
  const like =
    items.find((x) => at(x) === typed && (tag !== null || x.tag === null)) ??
    items.find((x) => parts(x.block.list?.label ?? "") === parts(form));
  return like === undefined ? null : { anchor: like.block.anchor, inPlace: false };
}
