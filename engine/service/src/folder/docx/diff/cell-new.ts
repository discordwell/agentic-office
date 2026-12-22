// An existing cell's paragraphs as forms: a paired paragraph's changed tag or marker (cell-form.ts formOps), and a run
// of new paragraphs between two paired ones, written as one insert after the paragraph before them (before the cell's
// first when none is), each made as a new line elsewhere is (cell-form.ts partPlan), with its indent, tab and
// alignment words and a comment on its words as operations once made, by "@j", its index in the insert.
import type { InlineToken } from "@agentic-office/contracts";
import type { AnchorId, DocOp, NewBlock } from "@agentic-office/types";
import {
  formKey,
  formOps,
  nearOf,
  partPlan,
  usedBy,
  type Near,
  type PartRef,
} from "./cell-form.ts";
import { withNumber } from "./cell-numbers.ts";
import type { CellPlace, NewCell, ReadCell } from "./cells.ts";
import type { CellPart, Collect } from "./collect.ts";
import { facesOn } from "./faces.ts";
import { movedPart } from "./moved-part.ts";
import { cellLookFields, NO_LOOK, type LookOff } from "./own-look.ts";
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

/** A cell paragraph's style's look as styles.md says it: what its own look's words taken off leave. */
export function styleOff(p: CellPlace, anchor: AnchorId): LookOff {
  const block = p.view.base.blocks.get(anchor)?.block;
  const style = block !== undefined && "style" in block ? block.style : null;
  return (style === null ? null : styleSpacing(p.view.base, style)) ?? NO_LOOK;
}

/**
 * A paired paragraph whose tag or marker changed: its style and list, as a body line's. Returns it as the paragraphs
 * after it read it, for a list they join.
 */
export function formPart(
  p: ReadCell,
  b: number,
  n: number,
  key: number,
  out: Collect,
  before: PartRef | null,
): PartRef {
  const was = p.forms.base[b] ?? null;
  const now = p.forms.now[n] ?? null;
  const typed = p.typed[n] ?? null;
  const anchor = p.ids[b] as AnchorId;
  const block = p.view.base.blocks.get(anchor)?.block;
  const shown = block !== undefined && "list" in block ? (block.list?.label ?? null) : null;
  const turned = p.turned[n] ?? null;
  const number = turned === "bullet" ? "•" : (typed ?? shown);
  const ref: PartRef = { anchor, pending: null, form: now, number };
  if (formKey(was) === formKey(now) && turned === null) return ref;
  const item = { typed, before, run: p.runs[n] ?? null, turned };
  const ops = formOps(p.view, anchor, { was, now }, item);
  if (ops.length > 0) out.change(key, { c: "format", anchor, at: p.at, ops });
  const joined = ops.flatMap((op) => (op.op === "set_list" ? [op.like ?? null] : []))[0] ?? null;
  return { ...ref, joined };
}

/** The cell's paragraph a new plain one copies: its first plain one, else its first. */
function nearIn(p: CellPlace): Near | null {
  const all = p.ids.map((a) => nearOf(p.view, a));
  return all.find((x) => x.plain) ?? all[0] ?? null;
}

/** A paragraph of the document a part names by its {anchor} that is not the cell's own: moved here, copied. */
export function sourceOf(p: CellPlace, n: number): AnchorId | null {
  const id = p.nowIds[n] ?? null;
  const b = id === null ? undefined : p.view.base.blocks.get(id)?.block;
  return id !== null && !p.ids.includes(id) && b !== undefined && "text" in b ? id : null;
}

/** One new paragraph of the run: the words written, its refusal if any, where it went, and its reference. */
export function addPart(
  p: ReadCell,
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
  const tokens = p.now[n] ?? [];
  const typed = p.typed[n] ?? null;
  const made = newPart(tokens);
  if ("refused" in made) {
    const part = withNumber(typed, made.instead);
    return { part, refused: made.refused, placed: null, ref: before };
  }
  const self = `@${run.blocks.length}` as AnchorId;
  const source = sourceOf(p, n);
  const near = nearIn(p);
  // A paragraph moved here is copied whole, but one a typed number makes an item is made as a new item is.
  const plan = partPlan(p.view, {
    form,
    source: typed === null ? source : null,
    self,
    near,
    made: false,
    before,
    typed,
    run: p.runs[n] ?? null,
  });
  if (source !== null) out.follows.push([source, p.at]);
  const moved =
    source !== null && plan.copy && plan.like === source ? movedPart(p, n, source, self) : null;
  // One moved whole leaves its place in the batch that puts it here, but an item, whose list a later part may name.
  for (const a of usedBy(moved === null ? plan : { ...plan, like: null })) out.copied.add(a);
  const like = plan.like ?? near?.anchor ?? null;
  const words = p.looks.now[n] ?? [];
  const off = like === null || like.startsWith("@") ? NO_LOOK : styleOff(p, like);
  const was = moved?.look ?? p.looks.base[0] ?? [];
  const own = words.length === 0 ? {} : cellLookFields(was, words, off);
  const fields = { ...p.ctx.cells, ...own };
  run.blocks.push(
    moved?.block ?? {
      text: made.text,
      ...(like === null ? {} : { like }),
      ...(plan.copy ? { copy: true as const } : {}),
      ...(made.marks.length > 0 ? { marks: made.marks } : {}),
      ...(made.fields === undefined ? {} : { fields: made.fields }),
    },
  );
  out.notes.push(...(moved?.notes ?? []));
  run.formats.push(
    ...(moved?.formats ?? []),
    ...plan.formats,
    ...(Object.keys(fields).length === 0
      ? []
      : [{ op: "set_paragraph" as const, anchor: self, ...fields }]),
    ...(moved === null ? facesOn(self, [], tokens) : []),
  );
  const number = typed ?? form?.label ?? null;
  return {
    part: withNumber(typed, tokens),
    refused: null,
    placed: { formats: run.formats, self },
    ref: { anchor: typed === null ? source : null, pending: self, form, number, joined: plan.joined },
  };
}
