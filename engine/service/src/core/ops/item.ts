// repeat_item: an item of a form's repeating section (fields/sections.ts) copied right after itself, or taken out. In a
// table an item is rows, each a line of its own; round whole paragraphs the section is one block, which changes. Both are
// written as tracked changes, and accepted at once in a direct call, as every other operation is.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName, RepeatItem } from "@agentic-office/types";
import { formSections, type SectionItem } from "../fields/sections.ts";
import { present } from "../projection/present.ts";
import { itemCopy, rowDeletion } from "../revisions/write/index.ts";
import { deletedParagraph } from "../revisions/write/runs.ts";
import { attr, children, fieldName, type Named, type Piece, type WBlock, type WDoc, type WPara } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";
import { contentProblem } from "./content.ts";
import { storyClosed } from "./insert.ts";
import type { Place } from "./place.ts";
import { tableTarget, type GridRow, type TableTarget } from "./table-grid.ts";
import { writeTableDrops } from "./table-drops.ts";
import { declareCopy } from "./table-move.ts";
import { minter, reshape } from "./table-write.ts";
import { found, locateTarget, ownBy, refuse, type Context, type Found, type Target } from "./targets.ts";
import { markFor, partOf, type Writer } from "./writer.ts";

export interface ItemPlan {
  readonly k: "item";
  readonly index: number;
  readonly op: OpId;
  readonly part: PartName;
  /** The block that holds the section, or the item's first row. */
  readonly target: Target;
  readonly item: SectionItem;
  /** The w:id of its copy; null where it goes. */
  readonly as: number | null;
  /** Its rows, in the table they are of; null for a section round whole paragraphs. */
  readonly rows: { readonly t: TableTarget; readonly rows: readonly GridRow[] } | null;
  readonly paragraphs: readonly WPara[];
  readonly notes: readonly [];
}

const issue = (index: number, path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].${path}`, problem, expected, didYouMean: null }],
});

/** Fields whose copy shows what the field does wherever it stands, or that a write refreshes (own-runs.ts). */
const COPIED = new Set(["REF", "PAGEREF", "NOTEREF", "DOCPROPERTY", "MERGEFIELD", "DATE", "SEQ"]);
const isCopied = (p: Piece): boolean => {
  if (p.k === "link" || p.k === "control") return p.children.every(isCopied);
  if (p.k === "field") return p.box === undefined && p.form === undefined && p.end >= 0 && COPIED.has(fieldName(p.instr)) && p.result.every(isCopied);
  return p.k !== "object" || p.construct === "drawing.inline" || p.construct.startsWith("break.");
};

/** The paragraphs of a story that stand in the element at `el`, those of tables and controls in it too. */
function paragraphsIn(n: Named, blocks: readonly WBlock[], el: number): WPara[] {
  const end = n.t.pair[el] ?? el;
  const walk = (some: readonly WBlock[]): WPara[] =>
    some.flatMap((b) => (b.k === "p" ? [b] : b.k === "sdt" ? walk(b.blocks) : b.rows.flatMap((r) => r.cells.flatMap((c) => walk(c.blocks)))));
  return walk(blocks).filter((p) => p.at > el && p.at < end);
}

export function resolveItem(c: Context, op: RepeatItem, index: number, id: OpId): Found<ItemPlan> {
  const located = locateTarget(c, op.anchor);
  if (!located.ok) return located;
  const t = located.value;
  const closed = storyClosed(c, t);
  if (closed !== null) return refuse(closed);
  const shown = formSections(c.state.doc).flatMap((s) => (s.scope !== t.block.scope ? [] : s.items.flatMap((item) => (item.raw === op.item && item.blocks.includes(t.index) ? [{ s, item }] : []))));
  const hit = shown[(op.nth ?? 1) - 1];
  const story = c.wdoc.stories.find((s) => s.scope === t.block.scope);
  if (hit === undefined || story === undefined) return refuse(issue(index, "item", `there is no item "${op.item}" on {${op.anchor}}`, "the w:id of an item of a repeating section there"));
  const { s, item } = hit;
  if (s.shut === "locked") return refuse({ code: "protected_part", anchor: t.anchor, part: "locked_control" });
  if (s.shut !== null) return refuse(issue(index, "item", s.shut === "tied" ? "the section's items are those of data in the file" : "the section is in a text box", "an item of another section"));
  if (item.isStruck) return refuse({ code: "no_change", index, why: "already_deleted" });
  if (op.as === undefined && s.items.filter((x) => !x.isStruck).length < 2) return refuse(issue(index, "item", "the section has no other item", "an item beside another one"));
  const paragraphs = paragraphsIn(story.named, story.blocks, item.at);
  for (const p of paragraphs) {
    const problem = op.as === undefined ? contentProblem(c, t, p) : copyProblem(c, t, p);
    if (problem !== null) return refuse(problem);
  }
  const plan = { k: "item" as const, index, op: id, part: story.part, target: t, item, as: op.as ?? null, paragraphs, notes: [] as const };
  if (!item.hasRows) return found({ ...plan, rows: null });
  const first = targetAt(t, item.blocks[0] ?? -1);
  const table = first === null ? null : tableTarget(c, first);
  if (table === null || !table.ok) return table ?? refuse({ code: "core_fault", guard: "post_write_check", id: "item rows" });
  const last = story.named.t.pair[item.at] ?? item.at;
  return found({ ...plan, rows: { t: table.value, rows: table.value.grid.rows.filter((r) => r.anchor !== null && r.w.at > item.at && r.w.at < last) } });
}

/** What a copy of a paragraph would have to leave out; null for nothing. */
function copyProblem(c: Context, t: Target, p: WPara): RefusalReason | null {
  const lost = p.pieces.filter((x) => !isCopied(x));
  if (lost.length === 0) return null;
  const shown = present(lost, c.wdoc);
  const [unit] = shown.units;
  if (unit !== undefined) return { code: "opaque_target", anchor: t.anchor, construct: unit.construct };
  return { code: "would_drop_atom", anchor: t.anchor, atoms: [shown.text], how: "missing" };
}

function targetAt(t: Target, index: number): Target | null {
  const [block, anchor] = [t.story.story.blocks[index], t.story.anchors[index]];
  return block === undefined || anchor === undefined ? null : { ...t, block, anchor, index };
}

/** The w:id of each control's copy: the one asked for, and for those in it the next that no control of the file has. */
function idsFrom(wdoc: WDoc, item: number, as: number): (control: number) => number {
  const taken = new Set(wdoc.stories.flatMap(({ named: n }) => n.name.flatMap((name, i) => (name === "w:id" && n.name[n.t.parent[i] ?? -1] === "w:sdtPr" ? [Number(attr(n, i, "w", "val"))] : []))));
  let next = as;
  return (control) => {
    if (control === item) return as;
    do next++;
    while (taken.has(next));
    return next;
  };
}

export function writeItem(w: Writer, wdoc: WDoc, plan: ItemPlan): void {
  if (plan.as === null) dropped(w, wdoc, plan);
  else copied(w, wdoc, plan, plan.as);
}

function copied(w: Writer, wdoc: WDoc, plan: ItemPlan, as: number): void {
  const { n, splices } = partOf(w, wdoc, plan.part);
  const at = elementRange(n.t, plan.item.at).to;
  const copy = itemCopy(n, plan.item.at, idsFrom(wdoc, plan.item.at, as), w.ids, w.ctx.stamp, plan.rows === null ? new Set() : goingOn(plan.rows.t.grid.rows, plan.rows.rows));
  splices.push({ from: at, to: at, text: copy.xml });
  if (plan.rows === null) return changed(w, plan);
  const { t, rows } = plan.rows;
  const mint = minter(w, plan.op);
  let place: Place = { after: rows.at(-1)?.anchor ?? null, into: null };
  const before = w.effect.inserted.length;
  for (const r of rows) {
    const from = targetAt(t.target, t.target.story.anchors.indexOf(r.anchor as AnchorId));
    if (from !== null && copy.kept.has(r.w.at)) place = { after: declareCopy(w, { op: plan.op, from }, copy.kept, mint, place), into: null };
  }
  // The fields in the new rows are the item's, which the call asked for.
  for (const x of w.effect.inserted.slice(before)) if (x.kind === "paragraph") declareFields(w, plan.op, x.anchor);
  reshape(w, plan.op, t.grid.anchor);
}

function dropped(w: Writer, wdoc: WDoc, plan: ItemPlan): void {
  if (plan.rows !== null) return writeTableDrops(w, wdoc, [{ k: "rows", ...plan.rows, whole: false, text: "" }], plan.op);
  const { n, splices } = partOf(w, wdoc, plan.part);
  const [from, to] = [plan.item.at, n.t.pair[plan.item.at] ?? plan.item.at];
  const rows = rowsIn(n, from, to);
  for (const r of rows) splices.push(...rowDeletion(n, r, w.ids, w.ctx.stamp));
  for (const p of plan.paragraphs) {
    if (rows.some((r) => p.at > r && p.at < (n.t.pair[r] ?? r))) continue;
    const gone = deletedParagraph(n, p.at, w.ids, w.ctx.stamp);
    if (gone.own && p.mark?.kind === "ins" && ownBy(w.ctx.stamp)(p.mark)) splices.push({ ...elementRange(n.t, p.at), text: "" });
    else {
      splices.push(...gone.splices);
      if (p.mark?.kind !== "del") markFor(w, plan.part, p.at, "del", plan.op);
    }
  }
  changed(w, plan);
}

/** The cells of an item's rows that begin a merge down their column which the row after the item still goes on with. */
function goingOn(all: readonly GridRow[], rows: readonly GridRow[]): Set<number> {
  const [first, last] = [all.indexOf(rows[0] as GridRow), all.indexOf(rows.at(-1) as GridRow)];
  const under = (row: GridRow | undefined, column: number): boolean => row?.cells.some((c) => c.column === column && c.w.vmerge === "continue") === true;
  return new Set(
    rows.flatMap((r) => r.cells.flatMap((c) => (c.w.vmerge === "restart" && first >= 0 && all.slice(all.indexOf(r) + 1, last + 2).every((x) => under(x, c.column)) && all[last + 1] !== undefined ? [c.w.at] : []))),
  );
}

/** The rows of the tables between two tokens, but those of a table in a cell, which go with its row. */
function rowsIn(n: Named, from: number, to: number): number[] {
  const out: number[] = [];
  const walk = (el: number): void => {
    for (const c of children(n, el)) if (n.name[c] === "w:tr") out.push(c);
    else if (["w:sdt", "w:sdtContent", "w:tbl"].includes(n.name[c] ?? "")) walk(c);
  };
  walk(from);
  return out.filter((r) => r < to);
}

function changed(w: Writer, { op, target }: ItemPlan): void {
  w.effect.changed.push({ op, anchor: target.anchor, before: "", after: "" });
  declareFields(w, op, target.anchor);
}
const declareFields = (w: Writer, op: OpId, on: AnchorId): void => void w.effect.constructs.push({ op, kind: "control", on, key: "", before: null, after: null });
