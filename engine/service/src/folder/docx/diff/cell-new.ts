// An existing cell's paragraphs as forms: a paired paragraph's changed tag or marker (cell-form.ts formOps), and a run
// of new paragraphs between two paired ones, written as one insert after the paragraph before them (before the cell's
// first when none is), each made as a new line elsewhere is (cell-form.ts partPlan), with its indent, tab and
// alignment words and a comment on its words as operations once made, by "@j", its index in the insert.
import type { InlineToken } from "@agentic-office/contracts";
import type { AnchorId, DocOp, NewBlock, SetParagraph } from "@agentic-office/types";
import {
  formKey,
  formOps,
  nearOf,
  partPlan,
  usedBy,
  type Near,
  type PartRef,
} from "./cell-form.ts";
import type { CellPlace, NewCell } from "./cells.ts";
import type { CellPart, Collect } from "./collect.ts";
import { facesOn } from "./faces.ts";
import { typedOf } from "./new-cells.ts";
import { cellLookFields } from "./own-look.ts";
import type { Refusal } from "./problems.ts";
import { styleSpacing } from "./styles.ts";

type Part = readonly InlineToken[];
export type PartMaker = (
  part: Part,
) => NewCell | { readonly refused: Refusal; readonly instead: Part };

/** A run of new paragraphs: one insert after the paragraph before them, else before the cell's first. */
export interface Run {
  readonly after: AnchorId | null;
  readonly before: AnchorId | null;
  readonly blocks: NewBlock[];
  readonly formats: DocOp[];
}

export function newRun(p: CellPlace, paired: number): Run {
  const after = paired < 0 ? null : (p.ids[paired] as AnchorId);
  return { after, before: after === null ? (p.ids[0] as AnchorId) : null, blocks: [], formats: [] };
}

export function flushRun(p: CellPlace, run: Run | null, key: number, out: Collect): void {
  if (run === null || run.blocks.length === 0) return;
  const { after, before, blocks, formats } = run;
  out.change(key, { c: "inserted", at: [p.at], after, before, blocks, formats });
}

/** A cell paragraph's style's alignment as styles.md says it, else left: what its alignment word taken off leaves. */
export function styleAlign(p: CellPlace, anchor: AnchorId): NonNullable<SetParagraph["align"]> {
  const block = p.view.base.blocks.get(anchor)?.block;
  const style = block !== undefined && "style" in block ? block.style : null;
  return (style === null ? null : styleSpacing(p.view.base, style)?.align) ?? "left";
}

/** A paired paragraph as the paragraphs after it read it, for a list they join. */
export function refOf(p: CellPlace, b: number, n: number): PartRef {
  const anchor = p.ids[b] as AnchorId;
  const block = p.view.base.blocks.get(anchor)?.block;
  const number = block !== undefined && "list" in block ? (block.list?.label ?? null) : null;
  return { anchor, pending: null, form: p.forms.now[n] ?? null, number };
}

/** A paired paragraph whose tag or marker changed: its style and list, as a body line's. */
export function formPart(
  p: CellPlace,
  b: number,
  n: number,
  key: number,
  out: Collect,
  before: PartRef | null,
): void {
  const was = p.forms.base[b] ?? null;
  const now = p.forms.now[n] ?? null;
  if (formKey(was) === formKey(now)) return;
  const anchor = p.ids[b] as AnchorId;
  const ops = formOps(p.view, anchor, was, now, before);
  if (ops.length > 0) out.change(key, { c: "format", anchor, at: p.at, ops });
}

/** The cell's paragraph a new plain one copies: its first plain one, else its first. */
function nearIn(p: CellPlace): Near | null {
  const all = p.ids.map((a) => nearOf(p.view, a));
  return all.find((x) => x.plain) ?? all[0] ?? null;
}

/** A paragraph of the document a part names by its {anchor} that is not the cell's own: moved here, copied. */
function sourceOf(p: CellPlace, n: number): AnchorId | null {
  const id = p.nowIds[n] ?? null;
  const b = id === null ? undefined : p.view.base.blocks.get(id)?.block;
  return id !== null && !p.ids.includes(id) && b !== undefined && "text" in b ? id : null;
}

/** One new paragraph of the run: the words written, its refusal if any, where it went, and its reference. */
export function addPart(
  p: CellPlace,
  n: number,
  run: Run,
  before: PartRef | null,
  out: Collect,
  newPart: PartMaker,
): {
  readonly part: Part;
  readonly refused: Refusal | null;
  readonly placed: CellPart | null;
  readonly ref: PartRef | null;
} {
  const form = p.forms.now[n] ?? null;
  const written = p.now[n] ?? [];
  const typed = typedOf(written, form);
  const made = newPart(typed.tokens);
  if ("refused" in made)
    return { part: made.instead, refused: made.refused, placed: null, ref: before };
  const self = `@${run.blocks.length}` as AnchorId;
  const source = sourceOf(p, n);
  const near = nearIn(p);
  const plan = partPlan(p.view, {
    form,
    source,
    self,
    near,
    made: false,
    before,
    typed: typed.typed,
  });
  if (source !== null) out.follows.push([source, p.at]);
  for (const a of usedBy(plan)) out.copied.add(a);
  const like = plan.like ?? near?.anchor ?? null;
  const words = p.looks.now[n] ?? [];
  const align = like === null || like.startsWith("@") ? "left" : styleAlign(p, like);
  const fields = words.length === 0 ? {} : cellLookFields(p.looks.base[0] ?? [], words, align);
  run.blocks.push({
    text: made.text,
    ...(like === null ? {} : { like }),
    ...(plan.copy ? { copy: true as const } : {}),
    ...(made.marks.length > 0 ? { marks: made.marks } : {}),
    ...(made.fields === undefined ? {} : { fields: made.fields }),
  });
  run.formats.push(
    ...plan.formats,
    ...(Object.keys(fields).length === 0
      ? []
      : [{ op: "set_paragraph" as const, anchor: self, ...fields }]),
    ...facesOn(self, [], typed.tokens),
  );
  const item =
    typed.typed !== null ? { ...(form ?? {}), marker: { m: "item" as const, level: 1 } } : form;
  const number = typed.typed ?? form?.label ?? null;
  return {
    part: written,
    refused: null,
    placed: { formats: run.formats, self },
    ref: { anchor: source, pending: self, form: item, number, joined: plan.joined },
  };
}
