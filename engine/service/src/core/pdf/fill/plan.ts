// The turn's earlier fills are replayed first from the turn's base, so `expect` is read against the draft and the
// update holds them all.
import type {
  FieldModel,
  OpFamily,
  PdfReceiptNote,
  PdfViewSwitches,
  RefusalReason,
} from "@agentic-office/contracts";
import { OP_FAMILIES } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { Beside } from "../laid/build.ts";
import type { MachineFonts } from "../print/shelf.ts";
import type { PdfModel } from "../read/index.ts";
import { calculations } from "./calc.ts";
import { storedOf } from "./expect.ts";
import { glyphProblem, planItem, type ItemContext, type PlannedItem } from "./items.ts";
import { drawingOf, textDrawing } from "./values.ts";
import {
  refused,
  type FieldWrite,
  type FillBase,
  type FillCall,
  type FillRefused,
  type FillStep,
  type Stored,
} from "./types.ts";
import { sharerStored, withLacking, xfaContext, type NodeWrite, type XfaContext } from "./xfa.ts";

export interface FillContext {
  readonly base: FillBase;
  readonly view: PdfViewSwitches;
  readonly call: FillCall;
  /** PDFium's reading of each field at open, by full name, which readers_disagree prints. */
  readonly pdfium: ReadonlyMap<string, string> | null;
  /** The typefaces at hand for letters that a field's own lacks; none where a value with such letters is refused. */
  readonly faces?: MachineFonts | null;
  /** The pictures and other files that the batch's marks name. */
  readonly beside?: Partial<Pick<Beside, "pictures" | "files">>;
}
export interface ComputedWrite {
  readonly field: FieldModel;
  readonly before: Stored;
  readonly text: string;
  readonly of: readonly AnchorId[];
}
export interface FillPlan {
  readonly ok: true;
  /** The batch's items, in the order sent. */
  readonly items: readonly PlannedItem[];
  /** Every field the turn's update writes, by anchor: the live fills, this batch, sharers and totals. */
  readonly writes: ReadonlyMap<AnchorId, FieldWrite>;
  readonly computed: readonly ComputedWrite[];
  readonly notComputed: readonly FieldModel[];
  readonly nodes: readonly NodeWrite[];
  /** The batch's repairs, skipped items and sharers. */
  readonly notes: readonly PdfReceiptNote[];
  readonly x: XfaContext;
  /**
   * The update takes the form's XFA layer out: it writes a value the XFA data has no place for, which Acrobat and
   * Reader, drawing the form from its XFA layer, would never show. Without the layer they draw the fields, as every
   * other viewer does, and its usage rights signature goes with it; else the XFA data is kept in step (nodes). A form
   * whose template computes or checks a value with a script, or whose scripts must still compute a field it changes,
   * keeps the layer, and the value stays in the AcroForm layer alone, as its receipt says.
   */
  readonly xfaOut: boolean;
}

/** The rights gate for one family, as the model read it at open: signatures, locks and the file's /P. */
export function forbiddenFor(model: PdfModel, family: OpFamily): RefusalReason | null {
  const rights = model.rights;
  const permit = rights.byFamily[family];
  if (permit.ok) return null;
  const sig = model.signatures.find((s) => s.key === permit.by);
  const allows: OpFamily[] = OP_FAMILIES.filter((f) => rights.byFamily[f].ok);
  return {
    code: "signature_forbids",
    family,
    by: permit.by,
    kind: permit.rule === "permissions" ? "permissions" : (sig?.kind ?? "certification"),
    signer: sig?.signer ?? null,
    rule: permit.rule,
    allows,
  };
}
const forbids = (cx: FillContext): RefusalReason | null => forbiddenFor(cx.base.model, "fill");

/** The checks of the batch as a whole: writable, every field there, no field named twice. */
function wholeBatch(cx: FillContext, batch: readonly FillStep[]): FillRefused | null {
  const { model } = cx.base;
  if (!model.writable.ok) return refused({ code: "file_read_only", why: model.writable.why });
  const fields = new Set((model.form?.fields ?? []).map((f) => f.anchor));
  const seen = new Map<AnchorId, number>();
  for (const [i, s] of batch.entries()) {
    if (!fields.has(s.fill.field))
      return refused({ code: "field_not_found", given: s.fill.field, closest: [] }, i);
    const first = seen.get(s.fill.field);
    if (first !== undefined)
      return refused({ code: "batch_overlap", first, second: i, anchor: s.fill.field }, i);
    seen.set(s.fill.field, i);
  }
  const no = batch.length === 0 ? null : forbids(cx);
  return no === null ? null : refused(no);
}

/** Two items that give one data node two values. */
function nodeOverlap(items: readonly PlannedItem[]): FillRefused | null {
  const byPath = new Map<string, PlannedItem>();
  for (const p of items) {
    if (p.node === null) continue;
    const other = byPath.get(p.node.path);
    if (other !== undefined && other.node !== null && other.node.value !== p.node.value)
      return refused(
        { code: "batch_overlap", first: other.index, second: p.index, anchor: p.field.anchor },
        p.index,
      );
    byPath.set(p.node.path, p);
  }
  return null;
}

const drawingFor = (f: FieldModel, s: Stored): FieldWrite["drawing"] => {
  if (s.k === "text")
    return f.kind === "text" || f.kind === "combo" ? textDrawing(s.text, f.format) : null;
  if (s.k === "state") return null;
  return drawingOf(f, s.exports);
};

/** The field's place in the template. */
const orderOf = (x: XfaContext, f: FieldModel): number => x.template?.fields.get(f.fullName)?.order ?? -1;

/** The item's write, its node's, and its sharers' writes. */
function written(
  cx: ItemContext,
  p: PlannedItem,
  writes: Map<AnchorId, FieldWrite>,
  nodes: Map<string, NodeWrite>,
): AnchorId[] {
  writes.set(p.field.anchor, {
    op: p.step.op,
    field: p.field,
    stored: p.value.stored,
    drawing: p.value.drawing,
    why: "fill",
    repaired: p.value.repaired,
  });
  if (p.node === null || p.field.xfaNode.kind !== "bound") return [];
  nodes.set(p.node.path, {
    anchor: p.field.anchor,
    path: p.node.path,
    value: p.node.value,
    node: p.node.node,
    order: orderOf(cx.x, p.field),
  });
  const shared: AnchorId[] = [];
  for (const a of p.field.xfaNode.shared) {
    const g = cx.fields.get(a);
    if (g === undefined) continue;
    const stored = sharerStored(cx.x, g, p.node.value);
    writes.set(a, {
      op: null,
      field: g,
      stored,
      drawing: drawingFor(g, stored),
      why: "xfa_shared",
      repaired: null,
    });
    shared.push(a);
  }
  return shared;
}

function itemContext(
  cx: FillContext,
  x: XfaContext,
  writes: ReadonlyMap<AnchorId, FieldWrite>,
): ItemContext {
  const fields = new Map((cx.base.model.form?.fields ?? []).map((f) => [f.anchor, f]));
  return {
    doc: cx.base.doc,
    model: cx.base.model,
    view: cx.view,
    call: cx.call,
    pdfium: cx.pdfium,
    faces: cx.faces ?? null,
    x,
    fields,
    now: (f) => writes.get(f.anchor)?.stored ?? storedOf(f),
  };
}

/** The turn's earlier fills replayed from its base, unguarded: they passed their guards when they landed. */
function replay(
  cx: ItemContext,
  live: readonly FillStep[],
  writes: Map<AnchorId, FieldWrite>,
  nodes: Map<string, NodeWrite>,
): FillRefused | null {
  for (const [i, s] of live.entries()) {
    const p = planItem(cx, s, i, false);
    if (!p.ok)
      return refused({ code: "core_fault", guard: "post_write_check", id: `replay of op ${s.op}` });
    if (!p.skipped) written(cx, p, writes, nodes);
  }
  return null;
}

function notesOf(
  items: readonly PlannedItem[],
  shared: ReadonlyMap<AnchorId, readonly AnchorId[]>,
): PdfReceiptNote[] {
  return items.flatMap((p): PdfReceiptNote[] => {
    if (p.skipped) return [{ note: "already_set", field: p.field.anchor }];
    const s = p.value.stored;
    const script: PdfReceiptNote[] =
      p.field.format?.f === "script" && s.k === "text" && s.text !== ""
        ? [{ note: "format_not_run", field: p.field.anchor }]
        : [];
    const r = p.value.repaired;
    const repaired: PdfReceiptNote[] =
      r === null
        ? []
        : [
            {
              note: "pdf_repaired",
              target: p.field.anchor,
              sent: r.sent,
              stored: p.value.stored.k === "text" ? p.value.stored.text : r.sent,
              rule: r.rule,
            },
          ];
    const with_ = shared.get(p.field.anchor) ?? [];
    return with_.length === 0
      ? [...repaired, ...script]
      : [...repaired, ...script, { note: "xfa_shared", field: p.field.anchor, with: with_ }];
  });
}

/** The simple totals the turn's values change, with the glyph check of each drawing. */
function totals(
  cx: ItemContext,
  writes: Map<AnchorId, FieldWrite>,
): { computed: ComputedWrite[]; notComputed: FieldModel[] } | FillRefused {
  const order = cx.model.form?.calcOrder ?? [];
  const calc = calculations(
    cx.fields,
    order,
    (a) => writes.get(a)?.stored ?? storedFor(cx, a),
    new Set(writes.keys()),
  );
  const computed: ComputedWrite[] = [];
  for (const c of calc.computed) {
    const stored: Stored = { k: "text", text: c.text };
    const drawing = drawingFor(c.field, stored);
    const glyphs = glyphProblem(cx, c.field, drawing, c.text);
    if (glyphs !== null) return refused(glyphs);
    computed.push({
      field: c.field,
      before: writes.get(c.field.anchor)?.stored ?? storedOf(c.field),
      text: c.text,
      of: c.of,
    });
    writes.set(c.field.anchor, {
      op: null,
      field: c.field,
      stored,
      drawing,
      why: "calculation",
      repaired: null,
    });
  }
  return { computed, notComputed: [...calc.notComputed] };
}

const storedFor = (cx: ItemContext, a: AnchorId): Stored | null => {
  const f = cx.fields.get(a);
  return f === undefined ? null : storedOf(f);
};

/** The batch planned on the turn's base after its live fills, or the first refusal. */
export function planFill(
  cx: FillContext,
  live: readonly FillStep[],
  batch: readonly FillStep[],
): FillPlan | FillRefused {
  const whole = wholeBatch(cx, batch);
  if (whole !== null) return whole;
  const x = xfaContext(cx.base.doc, cx.base.model.form?.fields ?? []);
  const writes = new Map<AnchorId, FieldWrite>();
  const nodes = new Map<string, NodeWrite>();
  const ic = itemContext(cx, x, writes);
  const replayed = replay(ic, live, writes, nodes);
  if (replayed !== null) return replayed;
  const items: PlannedItem[] = [];
  for (const [i, s] of batch.entries()) {
    const p = planItem(ic, s, i, true);
    if (!p.ok) return p;
    items.push(p);
  }
  const overlap = nodeOverlap(items);
  if (overlap !== null) return overlap;
  if (items.length > 0 && items.every((p) => p.skipped))
    return refused({ code: "no_change", index: 0, why: "already_filled" });
  const shared = new Map<AnchorId, readonly AnchorId[]>();
  for (const p of items) if (!p.skipped) shared.set(p.field.anchor, written(ic, p, writes, nodes));
  const t = totals(ic, writes);
  if ("reason" in t) return t;
  for (const c of t.computed) {
    const f = c.field;
    if (f.xfaNode.kind !== "bound") continue;
    const b = x.read.bindings.get(f.anchor);
    nodes.set(f.xfaNode.path, {
      anchor: f.anchor,
      path: f.xfaNode.path,
      value: c.text,
      node: b?.kind === "bound" ? b.node : null,
      order: orderOf(x, f),
    });
  }
  // A form whose template computes or checks a value with a script, or whose scripts must still compute a field, keeps
  // its XFA layer, where those scripts live.
  const xfaOut =
    x.read.layer.kind === "hybrid" &&
    !x.read.scripted &&
    t.notComputed.length === 0 &&
    [...writes.values()].some((w) => w.field.xfaNode.kind !== "bound");
  return {
    ok: true,
    items,
    writes,
    computed: t.computed,
    notComputed: t.notComputed,
    nodes: xfaOut ? [] : withLacking(x, [...nodes.values()], ic.fields, ic.now),
    notes: notesOf(items, shared),
    x,
    xfaOut,
  };
}
