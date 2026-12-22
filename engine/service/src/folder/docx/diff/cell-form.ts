// A cell paragraph's form (its style tag, heading or list marker and label) as a body line's: a paired paragraph's
// changed form is a set_style or set_list, and a new paragraph takes its look as a new line elsewhere does (walk.ts
// newBlock): a paragraph it was moved from, or one [like {anchor}] names, copied whole; a heading the document's
// heading of its level; an item the list of the item before it in its cell, or above it in its column, else (bulleted)
// the document's nearest bulleted item of its level, else a new list; a tag that style. A plain paragraph with no tag
// has the style most cell paragraphs have (render/body.ts cellDefaults).
import type { ProjectedBlock, TextBlock } from "@agentic-office/contracts";
import type { CellForm } from "@agentic-office/contracts/folder";
import type { AnchorId, DocOp, SetList } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import { tagOf } from "./block.ts";
import { followsOn, kindOfLabel, sameForm, typedForm, type ListKind } from "./lists.ts";
import { readLook } from "./looks.ts";
import { ownLookFields } from "./own-look.ts";

/** A cell paragraph as the save knows it: one the document has (its own, or one moved here), or a new one. */
export interface PartRef {
  /** The paragraph the document has that it is or copies. */
  readonly anchor: AnchorId | null;
  /** A new paragraph's anchor before the core mints it (plan/pending.ts). */
  readonly pending: AnchorId | null;
  readonly form: CellForm | null;
  /** An item's number as typed, or its list's label. */
  readonly number: string | null;
  /**
   * The item whose list a new item joins, the document's or one the save starts a list on: one after it joins that
   * item too, since joins are made in one batch, each judged on the draft before it (plan/cut.ts).
   */
  readonly joined?: AnchorId | null;
}

/** New items above a paragraph the save makes one, which starts their list: that one, and the first one's label. */
export interface ItemRun {
  readonly starter: AnchorId;
  readonly label: string | null;
}

/** How a new cell paragraph is made: the paragraph its insert copies and whether whole, and its operations once made. */
export interface PartPlan {
  readonly like: AnchorId | null;
  readonly copy: boolean;
  readonly formats: DocOp[];
  /** The item whose list it joins, as PartRef.joined. */
  readonly joined: AnchorId | null;
}

/** A paragraph a new one copies or starts from, and whether it is plain (no tag, heading or list) and an item. */
export interface Near {
  readonly anchor: AnchorId;
  readonly plain: boolean;
  readonly item: boolean;
}

/** What a new cell paragraph is: its form, a paragraph moved here, and its place among its cell's paragraphs. */
export interface NewPart {
  readonly form: CellForm | null;
  /** The paragraph moved here, which it copies whole. */
  readonly source: AnchorId | null;
  /** Its anchor in the save, which its formats name. */
  readonly self: AnchorId;
  /**
   * A paragraph of its cell its insert copies where its form asks for no other; for a cell's first paragraph, which
   * the row or table insert makes (`made`), the one that insert copies, null where it copies none of the document's.
   */
  readonly near: Near | null;
  readonly made: boolean;
  /** The paragraph before it in its cell, else the last of the cell above it, for its list. */
  readonly before: PartRef | null;
  /** A number typed before its words, "1.", which makes a numbered item. */
  readonly typed: string | null;
  /** The run it stands in whose list a paragraph the document has starts, itself or one below it (cell-numbers.ts). */
  readonly run?: ItemRun | null;
  /** The first bulleted item of each level, from 0, that its new table starts a list on, which its others join. */
  readonly bullets?: ReadonlyMap<number, AnchorId>;
}

/** The form of a paragraph the document has, as its cell or its line would show it. */
export function nearOf(view: BaseView, a: AnchorId): Near {
  const b = textOf(view, a);
  const plain = b !== null && b.kind === "paragraph" && b.style === cellDefault(view, "");
  return { anchor: a, plain, item: b?.kind === "list_item" };
}

const blockOf = (view: BaseView, a: AnchorId | null): ProjectedBlock | undefined =>
  a === null ? undefined : view.base.blocks.get(a)?.block;
const textOf = (view: BaseView, a: AnchorId | null): TextBlock | null => {
  const b = blockOf(view, a);
  return b !== undefined && "text" in b ? b : null;
};

/** The label an item of the document shows; null for a paragraph that is none. */
const labelOf = (view: BaseView, a: AnchorId): string | null => {
  const b = textOf(view, a);
  return b?.kind === "list_item" ? (b.list?.label ?? null) : null;
};

/** The item the document has that a new one joins the list of; null for one the save makes an item. */
const itemOf = (view: BaseView, like: AnchorId | undefined): AnchorId | null =>
  like !== undefined && textOf(view, like)?.kind === "list_item" ? like : null;

/** A cell paragraph's tag and marker: what a copy of a paragraph keeps, its label aside. */
export const formKey = (f: CellForm | null | undefined): string =>
  JSON.stringify([f?.tag ?? null, f?.marker ?? null]);

/** The style a cell paragraph with no tag has: its kind's in cells, else in the body. */
export const cellDefault = (view: BaseView, key: string): string | undefined =>
  view.cellDefaults.get(key) ?? view.defaults.get(key);

const keyOf = (form: CellForm | null): string =>
  form?.marker === undefined
    ? ""
    : form.marker.m === "heading"
      ? "#".repeat(form.marker.level)
      : "-";

/** The style a form asks for: its tag, its kind's default, or the document's heading of its level. */
export function formStyle(view: BaseView, form: CellForm | null): string | undefined {
  const tag = form?.tag ?? cellDefault(view, keyOf(form));
  if (tag !== undefined) return tag;
  return form?.marker?.m === "heading" ? headingStyle(view, form.marker.level) : undefined;
}

function headingStyle(view: BaseView, level: number): string {
  for (const { block } of view.base.blocks.values())
    if (block.kind === "heading" && block.headingLevel === level) return block.style;
  return `Heading ${level}`;
}

/** The document's first paragraph that a form's kind and style would copy: a heading of its level, else one of its tag. */
function kindLike(view: BaseView, form: CellForm | null): AnchorId | null {
  const style = formStyle(view, form);
  for (const { block } of view.base.blocks.values()) {
    if (!("text" in block) || block.kind === "list_item") continue;
    const heading = form?.marker?.m === "heading";
    if (heading && block.kind === "heading" && block.headingLevel === form.marker?.level)
      return block.anchor;
    if (!heading && form?.tag !== undefined && block.style === style && block.text.trim() !== "")
      return block.anchor;
  }
  return null;
}

/** The nearest bulleted item of the document at `level`, from 1. */
function bulletOf(view: BaseView, level: number): AnchorId | null {
  for (const { block } of view.base.blocks.values())
    if (
      block.kind === "list_item" &&
      (block.list?.level ?? 0) === level - 1 &&
      kindOfLabel(block.list?.label ?? null) === "bullet"
    )
      return block.anchor;
  return null;
}

/** The form a body paragraph's line shows, which a part that copies it must keep to copy it. */
export function lineForm(view: BaseView, a: AnchorId): CellForm | null {
  const line = view.entries.get(a)?.line;
  if (line?.kind !== "block") return null;
  const tag = tagOf(line.meta);
  const form: CellForm = {
    ...(tag === null ? {} : { tag }),
    ...(line.marker === null ? {} : { marker: line.marker }),
  };
  return Object.keys(form).length === 0 ? null : form;
}

/** An item's level, from 1; null for a paragraph that is no item. */
export const itemLevel = (form: CellForm | null | undefined): number | null =>
  form?.marker?.m === "item" ? form.marker.level : null;

/** Whether an item goes on in the list of the paragraph before it: an item of its level its own number follows. */
export const goesOn = (
  before: Pick<PartRef, "form" | "number"> | null,
  level: number | null,
  label: string | null,
): boolean =>
  level !== null &&
  itemLevel(before?.form) === level &&
  (kindOfLabel(label) !== "number" || followsOn(before?.number ?? null, label ?? ""));

/** The list a new item at `level` joins, or the new one it starts, as set_list's fields. */
function listOf(
  view: BaseView,
  p: NewPart,
  level: number,
): Pick<SetList, "like" | "kind" | "level" | "numbers"> {
  const own = p.typed ?? p.form?.label ?? null;
  const prior = goesOn(p.before, level, own) ? p.before : null;
  const join = prior?.joined ?? prior?.anchor ?? prior?.pending ?? null;
  if (join !== null && join !== p.self) return { like: join, level: level - 1 };
  const typed = p.run ? p.run.label : own;
  const kind: ListKind = kindOfLabel(typed) ?? "bullet";
  const bullet =
    kind === "bullet" ? (bulletOf(view, level) ?? p.bullets?.get(level - 1) ?? null) : null;
  if (bullet !== null) return { like: bullet, level: level - 1 };
  if (p.run && p.run.starter !== p.self) return { like: p.run.starter, level: level - 1 };
  // A paragraph already numbered (a new row's cell copies its row's) starts a new list only in a typed form, 1. too.
  const already =
    p.near?.item === true && (p.made || kindOfLabel(labelOf(view, p.near.anchor)) === "number");
  const numbers =
    kind === "number" && typed !== null
      ? (typedForm(typed) ?? (already ? typed : undefined))
      : undefined;
  return { kind, level: level - 1, ...(numbers === undefined ? {} : { numbers }) };
}

/** The list an item leaves its own for (cell-turned.ts): that of the paragraph before it, where it goes on, else its own. */
function turnedList(
  view: BaseView,
  item: Pick<NewPart, "typed" | "before">,
  kind: ListKind,
  level: number,
): Pick<SetList, "like" | "kind" | "level" | "numbers"> {
  const { typed, before } = item;
  const same = itemLevel(before?.form) === level && kindOfLabel(before?.number ?? null) === kind;
  const goes = same && (kind === "bullet" || followsOn(before?.number ?? null, typed ?? ""));
  const join = goes ? (before?.joined ?? before?.anchor ?? before?.pending ?? null) : null;
  const like = join ?? (kind === "bullet" ? bulletOf(view, level) : null);
  if (like !== null) return { like, level: level - 1 };
  const numbers = kind === "number" && typed !== null ? typedForm(typed) : undefined;
  return { kind, level: level - 1, ...(numbers === undefined ? {} : { numbers }) };
}

/** A paragraph's look a moved one keeps, as its line shows it: its spacing, keeps, alignment, indent and tabs. */
function lookOps(view: BaseView, from: AnchorId, self: AnchorId): DocOp[] {
  const line = view.entries.get(from)?.line;
  const meta = line?.kind === "block" ? line.meta : [];
  const fields = { ...readLook(meta, false).look?.para, ...ownLookFields([], meta) };
  return Object.keys(fields).length === 0 ? [] : [{ op: "set_paragraph", anchor: self, ...fields }];
}

/** The style a new paragraph has from what it copies (`near`), before its operations: the plain style for none. */
function styleBefore(view: BaseView, near: Near | null): string | null {
  const plain = cellDefault(view, "") ?? "Normal";
  if (near === null) return plain;
  return textOf(view, near.anchor)?.style ?? (near.plain ? plain : null);
}

/**
 * A paragraph made by the row's or table's insert copies `from` through operations: its style where the paragraph
 * has another, its list, and its look.
 */
function copiedOps(view: BaseView, from: AnchorId, p: NewPart): DocOp[] {
  const b = textOf(view, from);
  if (b === null) return [];
  const self = p.self;
  const style: DocOp[] =
    styleBefore(view, p.near) === b.style
      ? []
      : [{ op: "set_style", anchor: self, style: b.style }];
  const list: DocOp[] =
    b.kind === "list_item"
      ? [{ op: "set_list", anchor: self, like: from, level: b.list?.level ?? 0 }]
      : [];
  return [...style, ...list, ...lookOps(view, from, self)];
}

/**
 * The style most of the document's items of a kind have: what a new list of that kind looks like. One that numbers its
 * paragraphs itself in another form than the new list's, `typed`, as a contract's "Clause 1:", is no look of a list.
 */
function kindStyle(view: BaseView, kind: ListKind, typed: string): string | undefined {
  const count = new Map<string, number>();
  for (const { block } of view.base.blocks.values()) {
    if (block.kind !== "list_item") continue;
    const label = block.list?.label ?? null;
    if (kindOfLabel(label) !== kind) continue;
    const styled = view.base.styleListed?.has(block.anchor) === true;
    if (kind === "number" && styled && !sameForm(typed, label)) continue;
    count.set(block.style, (count.get(block.style) ?? 0) + 1);
  }
  return [...count].sort((a, b) => b[1] - a[1])[0]?.[0];
}

/**
 * The style a new paragraph is set to, where what it copies (`near`) would give another: its tag or heading style; an
 * item's with no tag, none from a plain paragraph, which set_list gives its list's look, else that of the item whose
 * list it joins, or of the document's items of its kind; a plain paragraph's, the plain style.
 */
function styleOps(
  view: BaseView,
  p: NewPart,
  list: Pick<SetList, "like" | "kind"> | null,
): DocOp[] {
  const plain = cellDefault(view, "") ?? "Normal";
  const near = p.near;
  const named = p.form?.tag !== undefined || p.form?.marker?.m === "heading";
  const fromPlain = near === null || near.plain;
  const joins = itemOf(view, list?.like);
  const kind: ListKind =
    p.typed !== null ? "number" : (kindOfLabel(p.form?.label ?? null) ?? "bullet");
  const item =
    list === null || fromPlain
      ? undefined
      : joins !== null
        ? textOf(view, joins)?.style
        : (kindStyle(view, list.kind ?? kind, p.typed ?? p.form?.label ?? "1.") ?? plain);
  const want = named ? formStyle(view, p.form) : (item ?? (fromPlain ? undefined : plain));
  const had = styleBefore(view, near);
  const style: DocOp[] =
    want === undefined || want === had ? [] : [{ op: "set_style", anchor: p.self, style: want }];
  const off: DocOp[] =
    list === null && near?.item === true ? [{ op: "set_list", anchor: p.self, remove: true }] : [];
  return [...style, ...off];
}

/**
 * A new item's set_list once `style` is set: a numbered list it starts is numbered as typed, 1. too, where the style
 * may number it already, since the core leaves an item of a numbered list in that list unless a form is typed.
 */
function listOp(p: NewPart, list: ReturnType<typeof listOf>, style: readonly DocOp[]): DocOp {
  const starts = list.kind === "number" && style.some((op) => op.op === "set_style");
  const numbers = starts ? { numbers: p.typed ?? p.form?.label ?? "1." } : {};
  return { op: "set_list", anchor: p.self, ...numbers, ...list };
}

/** How a new cell paragraph is made. */
export function partPlan(view: BaseView, p: NewPart): PartPlan {
  const from = p.source ?? p.form?.like ?? null;
  const fromItem = textOf(view, from)?.kind === "list_item" ? from : null;
  if (from !== null && textOf(view, from) !== null)
    return p.made
      ? { like: null, copy: false, formats: copiedOps(view, from, p), joined: fromItem }
      : { like: from, copy: true, formats: [], joined: fromItem };
  const level = itemLevel(p.form) ?? (p.typed !== null ? 1 : null);
  const list = level === null ? null : listOf(view, p, level);
  const own = p.made ? null : (p.near?.anchor ?? null);
  if (list !== null) {
    const joined = itemOf(view, list.like);
    // An item that joins a list the document has copies one of its items, in its list, as a new item line does.
    if (!p.made && joined !== null) {
      const near = { anchor: joined, plain: false, item: true };
      const formats = p.form?.tag === undefined ? [] : styleOps(view, { ...p, near }, list);
      return { like: joined, copy: false, formats, joined };
    }
    const style = styleOps(view, p, list);
    return {
      like: own,
      copy: false,
      formats: [...style, listOp(p, list, style)],
      joined: list.like ?? null,
    };
  }
  const kind = p.made || p.form === null ? null : kindLike(view, p.form);
  if (kind !== null) return { like: kind, copy: false, formats: [], joined: null };
  return { like: own, copy: false, formats: styleOps(view, p, null), joined: null };
}

/**
 * The document's paragraphs a plan copies or joins the list of: a save that deletes one deletes it after them
 * (cut.ts "away"), so a paragraph deleted and written again in a cell can join its own old list.
 */
export function usedBy(plan: PartPlan): AnchorId[] {
  const lists = plan.formats.flatMap((op) =>
    op.op === "set_list" && op.like !== undefined ? [op.like] : [],
  );
  return [plan.like, plan.joined, ...lists].filter(
    (a): a is AnchorId => a !== null && a !== undefined && !a.startsWith("@"),
  );
}

/**
 * A paired paragraph's form changed: its style, then its list, as a body line's (block.ts partOps). `item`: the number
 * typed before its words that makes it an item, the paragraph before it, its run, and the kind of the list it leaves
 * its own for.
 */
export function formOps(
  view: BaseView,
  anchor: AnchorId,
  forms: { readonly was: CellForm | null; readonly now: CellForm | null },
  { turned, ...item }: Pick<NewPart, "typed" | "before" | "run"> & {
    readonly turned: ListKind | null;
  },
): DocOp[] {
  const { was, now } = forms;
  const ops: DocOp[] = [];
  const style = formStyle(view, now);
  const [wasItem, isItem] = [itemLevel(was), itemLevel(now)];
  // A paragraph made an item with no tag takes the look set_list gives it, as Word's list buttons do.
  const listLook = wasItem === null && isItem !== null && now?.tag === undefined;
  if (style !== undefined && style !== formStyle(view, was) && !listLook)
    ops.push({ op: "set_style", anchor, style });
  if (wasItem !== null && isItem === null) ops.push({ op: "set_list", anchor, remove: true });
  else if (isItem !== null && wasItem === null) {
    const part: NewPart = {
      form: now,
      source: null,
      self: anchor,
      made: true,
      near: null,
      ...item,
    };
    ops.push({ op: "set_list", anchor, ...listOf(view, part, isItem) });
  } else if (wasItem !== null && isItem !== null && turned !== null)
    ops.push({ op: "set_list", anchor, ...turnedList(view, item, turned, isItem) });
  else if (wasItem !== null && isItem !== null && wasItem !== isItem)
    ops.push({ op: "set_list", anchor, level: isItem - 1 });
  return ops;
}
