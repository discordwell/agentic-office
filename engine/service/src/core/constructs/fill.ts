// fill_slot resolved: the content controls whose w:tag is the name, or the MERGEFIELDs of that name, every one unless
// `occurrence` picks one. Each is checked as an edit target first: the story's editability and the policy, then the
// control's kind, lock and list, a merge field's form, and any pending change inside it, as fill_place checks the one
// field it names (fill-place.ts). Typed, never forced.
import type { ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type { FillSlot, OpId } from "@agentic-office/types";
import { layoutOf, type Layout } from "../ops/layout.ts";
import {
  found,
  notEditable,
  ownBy,
  pendingChange,
  refuse,
  type Context,
  type Found,
  type Target,
} from "../ops/targets.ts";
import { markupIn } from "../ops/text.ts";
import type { DateControl, Named, Revision, WPara } from "../wml/index.ts";
import { dateOf } from "./date.ts";
import { textBlocks } from "./new-links.ts";
import type { OlderItem } from "./older.ts";
import { nearestSlots, slotKind, slotsOf, type Slot } from "./slots.ts";
import { issue, wordsOf } from "./words.ts";

export type FillItem =
  | {
      readonly k: "inline";
      readonly target: Target;
      readonly n: Named;
      readonly slot: Extract<Slot, { where: "inline" }>;
      /** The control's content laid out as a paragraph of its own. */
      readonly layout: Layout;
      readonly text: string;
      /** A date picker's date as w:fullDate stores it; null for any other control. */
      readonly full: string | null;
      /**
       * The words its data held where the file shows others still: Word puts them in their place as it opens the file,
       * so they are the ones struck, and a rejection gives them back.
       */
      readonly held?: string;
    }
  | {
      readonly k: "merge";
      readonly target: Target;
      readonly n: Named;
      readonly slot: Extract<Slot, { by: "merge_field" }>;
      readonly text: string;
    }
  | {
      readonly k: "block";
      readonly target: Target;
      readonly n: Named;
      readonly slot: Extract<Slot, { where: "block" }>;
      /** Texts only: a block control's fill writes no link (fill_block_links). */
      readonly blocks: readonly { readonly text: string }[];
      /** All it holds is the author's own pending insertion, as in a new item of a section: it gives way with no mark. */
      readonly isNew?: boolean;
    }
  | OlderItem;

/** The element a fill writes at, which no other fill of the batch may. */
export const filledAt = (i: FillItem): number =>
  i.k === "inline"
    ? i.slot.control.at
    : i.k === "merge"
      ? i.slot.field.at
      : i.k === "block"
        ? i.slot.sdt.at
        : i.field.at;

export interface FillPlan {
  readonly k: "fill";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly name: string;
  readonly items: readonly FillItem[];
}

function targetOf(c: Context, s: Slot): Target | null {
  const story = c.bound.stories[s.story];
  const block = story?.story.blocks[s.block];
  return story === undefined || block === undefined
    ? null
    : { anchor: s.anchor, story, index: s.block, block };
}

export function revisionProblem(
  c: Context,
  t: Target,
  revs: readonly Revision[],
  text: string,
  path: string,
): RefusalReason | null {
  const own = ownBy(c.stamp);
  const r = revs.find((x) => !own(x));
  return r === undefined ? null : { code: "overlaps_foreign_revision", anchor: t.anchor, revision: pendingChange(r, text) };
}

/** The pending changes inside a laid-out slot, the first one's text. */
export function pendingIn(layout: Layout): { revs: readonly Revision[]; text: string } {
  for (const s of layout.segments) {
    const revs = s.k === "atom" || s.k === "gone" ? s.revs : s.leaf.revs;
    if (revs.length > 0) return { revs, text: s.k === "text" ? s.text : "" };
  }
  return { revs: [], text: "" };
}

function valueProblem(op: FillSlot, kind: "text" | "blocks", path: string): RefusalReason | null {
  const want = kind === "text" ? op.text : op.blocks;
  const other = kind === "text" ? op.blocks : op.text;
  if (want === undefined || other !== undefined)
    return issue(
      `${path}.${kind}`,
      want === undefined ? "missing" : `this slot takes ${kind}, not both`,
      kind === "text"
        ? "text: the value, for an inline control or a merge field"
        : "blocks: the paragraphs, for a block control",
    );
  return null;
}

function controlProblem(
  c: Context,
  t: Target,
  s: Extract<Slot, { by: "control" }>,
  op: FillSlot,
  path: string,
): RefusalReason | null {
  const props = s.where === "block" ? s.sdt.props : s.control.props;
  if (slotKind(s) === null)
    return { code: "unsupported_in_v1", capability: "fill_kind", anchor: t.anchor };
  if (props.lock === "content" || props.lock === "both")
    return { code: "protected_part", anchor: t.anchor, part: "locked_control" };
  const bad = valueProblem(op, s.where === "block" ? "blocks" : "text", path);
  if (bad !== null) return bad;
  const items = props.items.map((i) => i.display);
  if (props.kind === "drop_down" && !items.includes(op.text ?? "")) {
    // The prompt stands in the list Word starts a control with, and is no choice.
    const prompt = props.placeholder && s.where === "inline" ? wordsOf(s.control.children) : null;
    return listProblem(op.text ?? "", s.name, items.filter((i) => i !== prompt), path);
  }
  return dateProblem(props.date, op.text ?? "", path);
}

/** Words that are no entry of the list a drop-down holds them to, with the list. */
export const listProblem = (
  text: string,
  name: string,
  items: readonly string[],
  path: string,
): RefusalReason =>
  issue(
    `${path}.text`,
    `"${text}" is not an item of the drop-down${name === "" ? "" : ` "${name}"`}`,
    `one of: ${items.map((i) => `"${i}"`).join(", ")}`,
    items[0] ?? null,
  );

/** A date picker's text read as a date (date.ts), or null for any other control. */
const pickedDate = (
  date: Pick<DateControl, "format" | "lid"> | null,
  text: string,
): ReturnType<typeof dateOf> =>
  date === null || date.format === null ? null : dateOf(text, { ...date, format: date.format });

/**
 * A date picker takes a date as it shows one, so the line reads back as written: a date in another form is refused
 * with the text the control would show.
 */
export function dateProblem(
  date: Pick<DateControl, "format" | "lid"> | null,
  text: string,
  path: string,
): RefusalReason | null {
  if (date === null || date.format === null) return null;
  const read = pickedDate(date, text);
  if (read === null)
    return issue(`${path}.text`, `"${text}" is not a date`, `a date written ${date.format}`);
  return read.shown === text
    ? null
    : issue(
        `${path}.text`,
        `"${text}" is not how the date field shows this date`,
        `"${read.shown}" between the quotes, the date written ${date.format}`,
        read.shown,
      );
}

function inlineItem(
  c: Context,
  t: Target,
  n: Named,
  s: Extract<Slot, { where: "inline" }>,
  op: FillSlot,
  path: string,
): Found<FillItem> {
  const para: WPara = { ...s.para, at: s.control.props.content, pieces: s.control.children };
  const layout = layoutOf(para, c.wdoc, (el) => n.name[el] === "w:t");
  if (layout === null)
    return refuse({ code: "core_fault", guard: "post_write_check", id: `fill layout ${t.anchor}` });
  if (layout.segments.some((x) => x.k === "atom"))
    return refuse(
      issue(
        `${path}.name`,
        `the control "${s.name}" holds ⟦…⟧ tokens, which a fill would remove`,
        "a control that holds only text",
      ),
    );
  const p = pendingIn(layout);
  const bad = revisionProblem(c, t, [...s.control.revs, ...p.revs], p.text, path);
  return bad !== null
    ? refuse(bad)
    : found({
        k: "inline",
        target: t,
        n,
        slot: s,
        layout,
        text: op.text ?? "",
        full: pickedDate(s.control.props.date, op.text ?? "")?.full ?? null,
      });
}

function mergeItem(
  c: Context,
  t: Target,
  n: Named,
  s: Extract<Slot, { by: "merge_field" }>,
  op: FillSlot,
  path: string,
): Found<FillItem> {
  if (slotKind(s) === null)
    return refuse({ code: "unsupported_in_v1", capability: "fill_kind", anchor: t.anchor });
  const bad = valueProblem(op, "text", path);
  if (bad !== null) return refuse(bad);
  if (s.field.end < 0)
    return refuse(
      issue(
        `${path}.name`,
        `the merge field "${s.name}" goes on past its paragraph`,
        "a merge field within one paragraph",
      ),
    );
  const rev = revisionProblem(c, t, s.field.revs, "", path);
  return rev !== null
    ? refuse(rev)
    : found({ k: "merge", target: t, n, slot: s, text: op.text ?? "" });
}

export function itemOf(c: Context, s: Slot, op: FillSlot, path: string): Found<FillItem> {
  const t = targetOf(c, s);
  const n = t === null ? undefined : c.wdoc.stories.find((x) => x.scope === t.block.scope)?.named;
  if (t === null || n === undefined)
    return refuse({ code: "core_fault", guard: "post_write_check", id: `slot ${s.anchor}` });
  const stop = notEditable(c, t);
  if (
    stop !== null &&
    !(s.by === "control" && s.where === "block" && stop.code === "opaque_target")
  )
    return refuse(stop);
  if (s.by === "merge_field") return mergeItem(c, t, n, s, op, path);
  if (s.by === "tag")
    return refuse({ code: "core_fault", guard: "post_write_check", id: "a tag is a replace_text" });
  const problem = controlProblem(c, t, s, op, path);
  if (problem !== null) return refuse(problem);
  return s.where === "inline" ? inlineItem(c, t, n, s, op, path) : blockItem(t, n, s, op, path);
}

function blockItem(
  t: Target,
  n: Named,
  s: Extract<Slot, { where: "block" }>,
  op: FillSlot,
  path: string,
): Found<FillItem> {
  const blocks = textBlocks(op.blocks ?? [], 0, `${path}.blocks`);
  if (!blocks.ok) return blocks;
  if (blocks.value.some((b) => (b.links ?? []).length > 0))
    return refuse({ code: "unsupported_in_v1", capability: "fill_block_links", anchor: t.anchor });
  if (s.sdt.blocks.some((b) => b.k !== "p"))
    return refuse(
      issue(
        `${path}.name`,
        `the block control "${s.name}" holds a table or a control`,
        "a block control of paragraphs",
      ),
    );
  const texts = blocks.value.map((b) => ({ text: b.text }));
  return found({ k: "block", target: t, n, slot: s, blocks: texts });
}

/** The shown text a slot holds now, for already_filled. */
function holds(item: FillItem): string | null {
  if (item.k === "inline") return item.slot.control.props.placeholder ? null : item.layout.text;
  return null;
}

/** A caller that fills by name may give an item's stored value: the list shows, and the control then says, its words. */
function asShown(s: Slot, op: FillSlot): FillSlot {
  const items = s.by === "control" && s.where === "inline" ? s.control.props.items : [];
  const item = items.find((i) => i.display === op.text) ?? items.find((i) => i.value === op.text);
  return item === undefined ? op : { ...op, text: item.display };
}

export function resolveFill(c: Context, op: FillSlot, index: number, id: OpId): Found<FillPlan> {
  const path = `ops[${index}]`;
  const all = slotsOf(c.bound);
  const named = all.filter((s) => s.by === op.by && s.name === op.name);
  if (named.length === 0)
    return refuse({
      code: "slot_not_found",
      name: op.name,
      candidates: nearestSlots(op.name, all),
    });
  const picked =
    op.occurrence === undefined ? named : named.slice(op.occurrence - 1, op.occurrence);
  if (picked.length === 0)
    return refuse(
      issue(`${path}.occurrence`, `"${op.name}" has ${named.length} slots`, `1 to ${named.length}`),
    );
  if (op.text !== undefined) {
    const markup = markupIn(op.text, index, `${path}.text`, false, "");
    if (markup !== null) return refuse(markup);
  }
  const items: FillItem[] = [];
  for (const s of picked) {
    const item = itemOf(c, s, asShown(s, op), path);
    if (!item.ok) return item;
    items.push(item.value);
  }
  const open = items.filter((i) => i.k !== "inline" || holds(i) !== i.text);
  if (open.length === 0) return refuse({ code: "no_change", index, why: "already_filled" });
  return found({ k: "fill", index, op: id, notes: [], name: op.name, items: open });
}
