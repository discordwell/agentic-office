// A table moved whole, as its lines cut from one place and put at another ask (NewBlock.moved). Direct, the table itself
// goes: its markup as it stands, so its merges, widths, styles, notes, comments and pending changes go along, and every
// block of it keeps its anchor. Tracked, a copy of it goes there marked inserted (revisions/write/table-copy.ts), under
// anchors of its own, and the batch's deletion strikes the table where it stood: Word records no move of a table's rows.
// A paragraph whose words' own runs do not hold all of it, one with a note, goes the same way, directly alone.
import type { AnchorId, InsertBlocks, OpId, PartName } from "@agentic-office/types";
import type { RefusalReason } from "@agentic-office/contracts";
import { tokensIn } from "@agentic-office/contracts/marks";
import { shownText } from "../projection/box-words.ts";
import { present } from "../projection/present.ts";
import { heldByRuns, tableCopy } from "../revisions/write/index.ts";
import type { WDoc, WTable } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";
import { goAsTheyStand } from "./paragraph-move.ts";
import { placeSaid, type Place } from "./place.ts";
import { lastParagraph } from "./table-drops.ts";
import { under } from "./table-grid.ts";
import { tableSpot, type TableSpot } from "./table-spot.ts";
import { declare, minter, placeTable } from "./table-write.ts";
import { found, locateTarget, refuse, type Context, type Found, type Target } from "./targets.ts";
import { partOf, type Writer } from "./writer.ts";

export interface TableMovePlan extends TableSpot {
  readonly k: "tablemove";
  readonly index: number;
  readonly op: OpId;
  readonly where: "before" | "after";
  readonly part: PartName;
  /** The block it goes beside. */
  readonly target: Target;
  /** The table where it stands, or the paragraph (paragraph-move.ts), which has no `table`. */
  readonly from: Target;
  readonly table: WTable | null;
  readonly notes: readonly [];
}

const issue = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** What of a table or a row no copy of it can hold: an object, a control, a note's mark, a field. */
export function notCopied(c: Context, t: Target): RefusalReason | null {
  for (const i of under(t.story, t.index)) {
    const block = t.story.story.blocks[i];
    const anchor = t.story.anchors[i] ?? t.anchor;
    if (block?.body.k === "opaque")
      return { code: "opaque_target", anchor, construct: block.body.construct };
    if (block?.source.k !== "p" || heldByRuns(block.source.para, true)) continue;
    const atoms = tokensIn(present(block.source.para.pieces, c.wdoc).text);
    return { code: "would_drop_atom", anchor, atoms: [...atoms], how: "missing" };
  }
  return null;
}

/** An insert_blocks op whose one block is a table of the file, at `t`. */
export function resolveTableMove(
  c: Context,
  op: InsertBlocks,
  index: number,
  id: OpId,
  t: Target,
): Found<TableMovePlan> {
  const b = op.blocks[0];
  const path = `ops[${index}].blocks[0].like`;
  if (b?.like === undefined || op.blocks.length !== 1)
    return refuse(issue(path, "no table", "the table's anchor, in one block"));
  const from = locateTarget(c, b.like);
  if (!from.ok) return from;
  const { source, path: own } = from.value.block;
  if (from.value.story !== t.story || (source.k === "p" ? !paragraphGoes(c, from.value) : source.k !== "tbl"))
    return refuse(issue(path, `{${b.like}} is no table of this part`, "a table of the same part"));
  if (own.every((x, k) => t.block.path[k] === x))
    return refuse(issue(`ops[${index}].anchor`, `{${t.anchor}} is in the table`, "a block beside it"));
  const spot = tableSpot(c, t, op, index);
  if (!spot.ok) return spot;
  if (source.k === "p" && spot.value.holds !== undefined)
    return refuse(issue(`ops[${index}].anchor`, `{${t.anchor}} ends a section`, "another paragraph"));
  const stop = c.tracked === true ? notCopied(c, from.value) : null;
  if (stop !== null) return refuse(stop);
  return found({
    ...spot.value,
    ...(source.k === "p" ? { gap: "none" as const } : {}),
    k: "tablemove",
    index,
    op: id,
    where: op.where,
    part: t.story.story.part,
    target: t,
    from: from.value,
    table: source.k === "tbl" ? source.table : null,
    notes: [],
  });
}

/** Whether the paragraph `t` can go elsewhere with its markup as it stands: in a direct save alone. */
const paragraphGoes = (c: Context, t: Target): boolean => {
  const n = c.wdoc.stories.find((s) => s.part === t.story.story.part)?.named;
  const s = t.block.source;
  return c.tracked !== true && n !== undefined && s.k === "p" && goAsTheyStand(n).has(s.para.at);
};

/** The copy's blocks declared as the table's or the row's own are drawn, each under its parent's copy; its own anchor. */
export function declareCopy(
  w: Writer,
  plan: { readonly op: OpId; readonly from: Target },
  kept: ReadonlySet<number>,
  mint: () => AnchorId,
  place: Place,
): AnchorId {
  const { story, index, block } = plan.from;
  const first = w.effect.inserted.length;
  const made = new Map<string, AnchorId>();
  const own = mint();
  declare(w, plan.op, own, block.kind, place);
  made.set(block.path.join("."), own);
  for (const i of under(story, index)) {
    const b = story.story.blocks[i];
    if (b === undefined) continue;
    const s = b.source;
    const at = s.k === "row" ? (s.cell?.at ?? s.row.at) : s.k === "tbl" ? s.table.at : s.k === "p" ? s.para.at : s.k === "sdt" ? s.sdt.at : -1;
    const into = made.get(b.path.slice(0, -1).join("."));
    if (!kept.has(at) || into === undefined) continue;
    const anchor = mint();
    declare(w, plan.op, anchor, b.kind, { after: null, into }, b.body.k === "text" || b.body.k === "opaque" ? shownText(b.body) : "");
    made.set(b.path.join("."), anchor);
    // A cell every paragraph of which a pending change takes shows none; its copy has the one it has to end with.
    const next = story.story.blocks[i + 1];
    if (b.kind === "cell" && next?.path.slice(0, b.path.length).join(".") !== b.path.join(".")) declare(w, plan.op, mint(), "paragraph", { after: null, into: anchor });
  }
  w.effect.inserted.splice(first, w.effect.inserted.length, ...w.effect.inserted.slice(first).map((x) => ({ ...x, copied: true as const })));
  return own;
}

export function writeTableMove(w: Writer, wdoc: WDoc, plan: TableMovePlan): void {
  const { n, splices } = partOf(w, wdoc, plan.part);
  const mint = minter(w, plan.op);
  const { table } = plan;
  const tight = table?.rows.every((r) => r.height?.rule === "exact") === true;
  if (w.ctx.mode === "tracked" && table !== null) {
    const copy = tableCopy(n, table, plan.element, w.ids, w.ctx.stamp);
    placeTable(w, n, splices, plan, copy.xml, tight, mint, (place) =>
      declareCopy(w, plan, copy.kept, mint, place),
    );
    return;
  }
  const { anchor, block } = plan.from;
  const own = table?.at ?? (block.source.k === "p" ? block.source.para.at : -1);
  if (table !== null) splices.push(...lastParagraph(w, n, own, anchor, plan.op));
  const was = elementRange(n.t, own);
  const xml = n.t.source.slice(was.from, was.to);
  placeTable(w, n, splices, plan, xml, tight, mint, (place) => {
    const whole = { kind: block.kind, moved: true as const, ...placeSaid(place) };
    w.effect.inserted.push({ op: plan.op, anchor, afterAnchor: place.after, text: "", ...whole });
    return anchor;
  });
  splices.push({ ...was, text: "" });
}
