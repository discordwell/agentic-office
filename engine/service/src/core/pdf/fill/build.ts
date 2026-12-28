// The turn's one update: rebuilt from the turn's base with every write the plan holds. A field gets /V (a list /I too,
// and a combo that has one); a box or radio each widget's /AS, its own appearances kept but a second on look that draws
// nothing, which is named Off, and a new version of the look it shows where that look draws only with the form's /DR,
// or looks of its own for the state set and Off where it has none for its states (states.ts); a text, combo or list widget a new normal appearance, a new version of its
// old /AP /N stream when that stream is its own, else a new object its /AP names; the datasets stream its spliced
// packet; a widget whose fixed size was drawn smaller, or whose automatic multiline size PDFKit would cut, the size
// drawn in its own /DA, and the form's own size back where an earlier save stored a smaller one; a box that cuts its
// value or draws it under the form's size, on an unsigned form with no XFA layer, a /Rect grown within its printed
// cell, or a one-line box the multi-line flag (fit.ts), and the form's own /Rect and flags back where an earlier save
// changed them for another value; the form's /NeedAppearances taken out where every field then
// shows by its own look, else ZapfDingbats added to its font list, an object of its own, where a box is ticked
// (own-looks.ts). Nothing else: no /MK, other flags, /Info or XMP. Strings are ASCII bytes when every character is
// ASCII, else UTF-16BE with a byte order mark; a chosen option is in the bytes its /Opt entry holds (form/fields.ts
// optionBytes).
import type {
  ChangeWhy,
  FieldModel,
  PdfApplied,
  PdfEffect,
  WidgetModel,
} from "@agentic-office/contracts";
import type { AnchorId, ObjRef } from "@agentic-office/types";
import { optionBytes } from "../form/fields.ts";
import { daBytes, onStatesOf } from "../form/widgets.ts";
import {
  daSize,
  dictOf,
  MULTILINE,
  newRef,
  numOf,
  pdfArray,
  pdfDict,
  pdfName,
  pdfNum,
  pdfRef,
  pdfStr,
  refOf,
  sameBox,
  withDaSize,
  type ObjectChange,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import type { MachineFonts } from "../print/shelf.ts";
import { at, boxOf, catalogOf, terminalFields, type PdfModel } from "../read/index.ts";
import { appearance, withNormal, wrapping, type Drawing } from "./appearance.ts";
import { AS_IS, drawnAs, fitOf, isGrown, printedBeside, type Fit } from "./fit.ts";
import { drawFont, type DrawFont } from "./fonts.ts";
import { Lent, wordsOf } from "./lend.ts";
import { pdfkitOver, startsLower } from "./layout.ts";
import { printIn, rulesIn } from "./obstacles.ts";
import { forDrawingViewers } from "./own-looks.ts";
import type { FillPlan } from "./plan.ts";
import {
  isEmpty,
  refused,
  storedText,
  type FieldWrite,
  type FillBase,
  type FillRefused,
} from "./types.ts";
import { blankLooksOff, selfDrawn, stateLooks } from "./states.ts";
import { textBytes } from "./text-bytes.ts";
import { splicedDatasets, xfaOutChanges } from "./xfa.ts";

export interface Built {
  readonly ok: true;
  /** The base followed by the update. */
  readonly bytes: Uint8Array;
  readonly changes: readonly ObjectChange[];
  /** The numbers append gave the new objects. */
  readonly added: readonly ObjRef[];
  readonly effect: PdfEffect;
  /** Each font and size a value was drawn in, "Helv 10". */
  readonly drawnIn: readonly string[];
  /** Each field whose drawn value its box does not show whole, with what is left out. */
  readonly cut: PdfApplied["cut"];
  /** Each field whose /DA size was set to the size its whole value was drawn at: from 0 when it was automatic. */
  readonly resized: PdfApplied["resized"];
  /** Each one-line box set to wrap, with the lines and size its value is drawn in. */
  readonly wrapped: PdfApplied["wrapped"];
  /** Each box grown within its printed cell, with its width and height before and after. */
  readonly widened: PdfApplied["widened"];
  /** Each box set back to what the form itself sets, which an earlier save changed to fit another value. */
  readonly restored: PdfApplied["restored"];
  /** Each value drawn a point or more under the text printed level with its box. */
  readonly belowPrinted: PdfApplied["belowPrinted"];
  readonly underPrint: PdfApplied["underPrint"];
  readonly overRules: PdfApplied["overRules"];
}

/** Key edits gathered per object, then applied to its base value in one change. */
class Edits {
  private readonly byRef = new Map<
    ObjRef,
    { why: ChangeWhy; sets: Map<string, PdfValue | null> }
  >();

  set(ref: ObjRef, why: ChangeWhy, key: string, value: PdfValue | null): void {
    const e = this.byRef.get(ref) ?? { why, sets: new Map<string, PdfValue | null>() };
    if (why === "fill") e.why = "fill";
    e.sets.set(key, value);
    this.byRef.set(ref, e);
  }

  changes(doc: ObjectDoc): ObjectChange[] {
    return [...this.byRef].flatMap(([ref, e]) => {
      const base = doc.get(ref);
      const dict = dictOf(base);
      if (base === null || dict === null) return [];
      const next = new Map(dict);
      for (const [k, v] of e.sets) {
        if (v === null) next.delete(k);
        else next.set(k, v);
      }
      const value: PdfValue =
        base.t === "stream"
          ? { t: "stream", v: { dict: next, raw: base.v.raw } }
          : { t: "dict", v: next };
      return [{ ref, value, why: e.why }];
    });
  }
}

/**
 * /V, and /I on a list or on a combo that holds one: PDF.js reads the chosen option from /I before /V, so a combo
 * whose /I still names its old option reads as that option (USCIS I-134's states, /I [0]).
 */
function valueEdits(doc: ObjectDoc, edits: Edits, w: FieldWrite): void {
  const ref = w.field.ref;
  const s = w.stored;
  if (s.k === "state") {
    edits.set(ref, w.why, "V", pdfName(s.state.slice(1)));
    return;
  }
  const chosen = s.k === "text" ? [s.text] : s.exports;
  if (s.k === "text") edits.set(ref, w.why, "V", pdfStr(textBytes(s.text)));
  else {
    const strs = s.exports.map((e) => pdfStr(optionBytes(doc, ref, e) ?? textBytes(e)));
    edits.set(
      ref,
      w.why,
      "V",
      // Viewers show a choice field with no /V at its default (/DV): one that is emptied says so.
      strs.length === 0 ? (w.field.defaultValue === null ? null : pdfStr(new Uint8Array())) : strs.length === 1 ? (strs[0] ?? null) : pdfArray(strs),
    );
  }
  const choice = w.field.kind === "combo" || w.field.kind === "list";
  if (!choice || (w.field.kind === "combo" && dictOf(doc.get(ref))?.get("I") === undefined)) return;
  const ix = chosen
    .map((e) => w.field.choices.findIndex((c) => c.export === e))
    .filter((i) => i >= 0)
    .sort((a, b) => a - b);
  edits.set(ref, w.why, "I", ix.length === 0 ? null : pdfArray(ix.map(pdfNum)));
}

/** Each widget's /AS, and the look of the state it shows made to draw by itself, once for a look widgets share. */
function stateEdits(
  doc: ObjectDoc,
  edits: Edits,
  w: FieldWrite,
  widgets: readonly ObjRef[],
  looks: ObjectChange[],
): void {
  if (w.stored.k !== "state") return;
  const state = w.stored.state;
  for (const ref of widgets) {
    const on = onStatesOf(doc, ref).map((s) => `/${s}`);
    const model = w.field.widgets.find((x) => x.ref === ref);
    if (on.length === 0 && state !== "/Off" && model !== undefined) {
      lookedState(doc, edits, w, state.slice(1), model, looks);
      continue;
    }
    const shown = on.includes(state) ? state.slice(1) : "Off";
    edits.set(ref, w.why, "AS", pdfName(shown));
    for (const s of blankLooksOff(doc, ref)) edits.set(s.ref, w.why, s.key, s.value);
    const look = selfDrawn(doc, ref, shown, w.field.kind === "radio");
    if (look !== null && !looks.some((c) => c.ref === look.ref))
      looks.push({ ref: look.ref, value: look.value, why: w.why });
  }
}

/** A widget with no looks for its states given both, its on look named `state`, and set to `state`. */
function lookedState(
  doc: ObjectDoc,
  edits: Edits,
  w: FieldWrite,
  state: string,
  model: WidgetModel,
  looks: ObjectChange[],
): void {
  const widget = { t: "ref", v: model.ref } as const;
  const { on, off } = stateLooks(doc, widget, model, w.field.kind === "radio");
  const k = looks.filter((c) => c.ref === "new").length;
  looks.push({ ref: "new", value: on, why: w.why }, { ref: "new", value: off, why: w.why });
  const states = pdfDict([
    [state, pdfRef(newRef(doc, k))],
    ["Off", pdfRef(newRef(doc, k + 1))],
  ]);
  edits.set(model.ref, w.why, "AP", withNormal(doc, widget, states));
  edits.set(model.ref, w.why, "AS", pdfName(state));
}

interface Drawn {
  readonly changes: ObjectChange[];
  readonly fonts: Set<string>;
  readonly cut: Map<AnchorId, string>;
  readonly resized: Map<AnchorId, Resized>;
  readonly wrapped: Map<AnchorId, { readonly lines: number; readonly size: number }>;
  readonly widened: Map<AnchorId, Omit<PdfApplied["widened"][number], "anchor">>;
  readonly belowPrinted: Map<AnchorId, Omit<PdfApplied["belowPrinted"][number], "anchor">>;
  readonly underPrint: Set<AnchorId>;
  readonly overRules: Set<AnchorId>;
  /** Each widget a new normal look is drawn for. */
  readonly looks: Set<ObjRef>;
}

/** /AP /N refs and how many widgets name each: a stream one widget names alone is redrawn in place. */
function normalUses(doc: ObjectDoc, widgets: readonly ObjRef[]): Map<ObjRef, number> {
  const out = new Map<ObjRef, number>();
  for (const w of widgets) {
    const n = refOf(dictOf(at(doc, { t: "ref", v: w }, "AP"))?.get("N"));
    if (n !== null) out.set(n, (out.get(n) ?? 0) + 1);
  }
  return out;
}

type Resized = Omit<PdfApplied["resized"][number], "anchor">;

/**
 * The size viewers lay a value out at, `to`, written into the widget's own /DA where it holds another, `held`; never
 * into a parent's or the form's, which other fields read. PDFKit lays /V out itself at /DA's size, or at 12 pt for an
 * automatic one, and there it cut. The widget's look holds the size the form sets it (form-own.ts).
 */
function sizeEdit(
  doc: ObjectDoc,
  edits: Edits,
  w: FieldWrite,
  widget: WidgetModel,
  s: { readonly held: number; readonly to: number },
): Resized | null {
  if (w.field.lockedBy.length > 0) return null;
  if (Math.abs(s.to - s.held) > 0.05) {
    const da = daBytes(doc, widget.ref, w.field.ref, at(doc, catalogOf(doc), "AcroForm"));
    const next = da === null ? null : withDaSize(da, s.to);
    if (next === null) return null;
    edits.set(widget.ref, w.why, "DA", pdfStr(next));
  }
  const form = widget.look.size;
  return { from: s.held, to: s.to, ...(Math.abs(form - s.held) > 0.05 ? { form } : {}) };
}

/** The typeface a widget's drawing is set in; null where the form has none. */
type FontOf = (widget: WidgetModel, drawing: Drawing) => DrawFont | null;

/** How `w`'s value is made whole (fit.ts): /Ff gains the multi-line bit, a grown widget its new /Rect. */
function fitEdits(
  doc: ObjectDoc,
  model: PdfModel,
  edits: Edits,
  drawn: Drawn,
  w: FieldWrite,
  c: { readonly may: boolean; readonly flags: number },
  fontOf: FontOf,
): Fit {
  const first = w.field.widgets[0];
  const font = first === undefined || w.drawing === null ? null : fontOf(first, w.drawing);
  if (w.drawing === null || first === undefined || font === null) return AS_IS;
  const fit = fitOf(model, font, w.field, w.drawing, c.may);
  if (fit.wraps) edits.set(w.field.ref, w.why, "Ff", pdfNum(c.flags | MULTILINE));
  if (fit.widened === null) return fit;
  // The box as the file has it: an earlier save of ours may have grown it already, as far or almost.
  const now = boxOf(doc, at(doc, { t: "ref", v: fit.widened.ref }, "Rect")) ?? first.box;
  if (sameBox(now, fit.widened.box)) return fit;
  edits.set(fit.widened.ref, w.why, "Rect", pdfArray(fit.widened.box.map(pdfNum)));
  const size = ([x0, y0, x1, y1]: WidgetModel["box"]): readonly [number, number] => [Math.abs(x1 - x0), Math.abs(y1 - y0)];
  const [[from, fromHeight], [to, toHeight]] = [size(now), size(fit.widened.box)];
  if (isGrown(to - from, toHeight - fromHeight)) drawn.widened.set(w.field.anchor, { from, to, fromHeight, toHeight });
  return fit;
}

/**
 * A box an earlier save of ours set to wrap or grew for another value, given back the form's own /Ff and /Rect where
 * this value fits without them. `w`'s widgets are as the form sets them (form-own.ts).
 */
function restoreEdits(
  doc: ObjectDoc,
  model: PdfModel,
  edits: Edits,
  w: FieldWrite,
  c: { readonly may: boolean; readonly flags: number; readonly fit: Fit },
): Omit<PdfApplied["restored"][number], "anchor"> | null {
  if (!c.may || w.drawing === null || w.field.kind !== "text") return null;
  const form = model.formOwn.flags.get(w.field.ref);
  const wraps = (flags: number): boolean => (flags & MULTILINE) !== 0;
  const line = form !== undefined && !wraps(form.all) && wraps(c.flags) && !c.fit.wraps;
  if (line) edits.set(w.field.ref, w.why, "Ff", form.own === null ? null : pdfNum(form.own));
  const grown = w.field.widgets.filter((x) => {
    const now = boxOf(doc, at(doc, { t: "ref", v: x.ref }, "Rect"));
    const drawable = drawFont(doc, x.look.fontName) !== null;
    return drawable && x.ref !== c.fit.widened?.ref && now !== null && !sameBox(x.box, now);
  });
  for (const x of grown) edits.set(x.ref, w.why, "Rect", pdfArray(x.box.map(pdfNum)));
  return line || grown.length > 0 ? { line, box: grown.length > 0 } : null;
}

/** What a widget's drawing tells the receipt: wrap, font, size, cut, rules, a stored size, a larger size beside it. */
function recordDrawn(
  drawn: Drawn,
  anchor: AnchorId,
  d: {
    readonly wraps: boolean;
    readonly ruledOver: boolean;
    readonly font: string;
    readonly size: number;
    readonly lines: number;
    readonly cut: string | null;
    readonly resized: Resized | null;
    readonly printed: number | null;
    readonly viewed: number;
    readonly automatic: boolean;
    readonly box: { readonly w: number; readonly h: number };
  },
): void {
  if (d.wraps && !drawn.wrapped.has(anchor))
    drawn.wrapped.set(anchor, { lines: d.lines, size: d.size });
  // A line PDFKit, laying /V out itself from the box's top, runs over a rule printed across the box.
  if (d.ruledOver) drawn.overRules.add(anchor);
  drawn.fonts.add(`${d.font} ${Math.round(d.size * 10) / 10}`);
  if (d.cut !== null && !drawn.cut.has(anchor)) drawn.cut.set(anchor, d.cut);
  if (d.resized !== null && !drawn.resized.has(anchor)) drawn.resized.set(anchor, d.resized);
  if (d.printed !== null && !drawn.belowPrinted.has(anchor)) {
    const { w: width, h: height } = d.box;
    const { viewed: size, automatic, printed } = d;
    drawn.belowPrinted.set(anchor, { size, automatic, printed, width, height });
  }
}

function drawEdits(
  doc: ObjectDoc,
  edits: Edits,
  w: FieldWrite,
  uses: ReadonlyMap<ObjRef, number>,
  drawn: Drawn,
  fit: Fit,
  model: PdfModel,
  fontOf: FontOf,
): void {
  const d = w.drawing;
  if (d === null) return;
  const field = fit.wraps ? wrapping(w.field) : w.field;
  for (const widget of w.field.widgets) {
    const font = fontOf(widget, d);
    if (font === null) continue;
    const value: PdfValue = { t: "ref", v: widget.ref };
    const as = drawnAs(widget, fit);
    const print = field.flags.multiline ? printIn(model, as) : [];
    const ruled = rulesIn(model, as);
    const rules = [...ruled, ...print];
    if (print.length > 0 && !(d.kind === "text" && startsLower(d.text)))
      drawn.underPrint.add(w.field.anchor);
    const laid = appearance(doc, value, field, as, font, d, rules);
    const { stream, size, cut, lines, box } = laid;
    // A viewer that lays the list out itself begins at the same row.
    const first = numOf(dictOf(doc.get(w.field.ref))?.get("TI")) ?? 0;
    if (d.kind === "rows" && laid.from !== first) edits.set(w.field.ref, w.why, "TI", laid.from === 0 ? null : pdfNum(laid.from));
    // A size under the floor is written whatever the form's was. Viewers lay /V out at what /DA then holds: the size
    // drawn where it is under the form's, else the form's own, which an earlier save that drew smaller replaced.
    const fitted = laid.store || fit.below !== null;
    const kept = fitted ? size : widget.look.size;
    const held = daSize(widget.look.da ?? "");
    // The receipt names a size set, and one drawn under the form's that an earlier save already stored.
    const resized =
      held !== null &&
      (Math.abs(kept - held) > 0.05 || (fitted && Math.abs(widget.look.size - held) > 0.05))
        ? sizeEdit(doc, edits, w, widget, { held, to: kept })
        : null;
    const viewed = kept <= 0 ? size : kept;
    const ruledOver =
      field.flags.multiline &&
      d.kind === "text" &&
      pdfkitOver(font, box, d.text, widget.look.size, { size, store: fitted }, ruled).length > 0;
    recordDrawn(drawn, w.field.anchor, {
      wraps: fit.wraps,
      ruledOver,
      font: font.name,
      size,
      lines,
      cut,
      resized,
      printed: printedBeside(model, as, viewed),
      viewed,
      automatic: kept <= 0,
      box,
    });
    drawn.looks.add(widget.ref);
    const n = refOf(dictOf(at(doc, value, "AP"))?.get("N"));
    if (n !== null && uses.get(n) === 1 && doc.get(n)?.t === "stream") {
      drawn.changes.push({ ref: n, value: stream, why: w.why });
      continue;
    }
    const k = drawn.changes.filter((c) => c.ref === "new").length;
    drawn.changes.push({ ref: "new", value: stream, why: w.why });
    edits.set(widget.ref, w.why, "AP", withNormal(doc, value, pdfRef(newRef(doc, k))));
  }
}

const shownOf = (w: FieldWrite): string => {
  const d = w.drawing;
  if (d?.kind === "text") return d.text;
  if (d?.kind === "rows") return d.chosen.map((i) => d.rows[i] ?? "").join("\n");
  return w.stored.k === "state" && w.stored.state !== "/Off" ? "checked" : "not checked";
};

function effectOf(base: FillBase, plan: FillPlan, changes: readonly ObjectChange[]): PdfEffect {
  return {
    format: "pdf",
    prefixBytes: base.doc.bytes.length,
    objects: changes.map((c) => ({ ref: c.ref, why: c.why })),
    fields: [...plan.writes.values()].map((w) => ({
      op: w.op,
      anchor: w.field.anchor,
      // A list's exports one a line, as `shown` holds its rows; the readers read the first.
      stored: isEmpty(w.stored)
        ? null
        : w.stored.k === "chosen"
          ? w.stored.exports.join("\n")
          : storedText(w.stored),
      shown: shownOf(w),
    })),
    nodes: plan.nodes.flatMap((n) => (n.anchor === null ? [] : [{ anchor: n.anchor, path: n.path, value: n.value }])),
    notes: [],
    pageOrder: base.model.pages.map((p) => p.key),
    rotations: base.model.pages.map((p) => ({ page: p.key, rotate: p.rotate })),
  };
}

/** A text field as the update draws it: its first widget in its grown box at its drawn size, and what it draws. */
export interface FieldDrawn {
  readonly field: FieldModel;
  readonly widget: WidgetModel;
  readonly drawing: Drawing;
}
/** Each field the update draws, by anchor. */
export type FieldsDrawn = ReadonlyMap<AnchorId, FieldDrawn>;

/**
 * Changes another part of the turn adds after the fill's, given how many new objects the fill's make and each field
 * the fill draws, by anchor.
 */
export type MoreChanges = (
  newObjects: number,
  drawn: FieldsDrawn,
) => { readonly changes: readonly ObjectChange[]; readonly notes: PdfEffect["notes"] } | string;

/** The turn's update on its base, or why it cannot be written. */
export function buildUpdate(
  base: FillBase,
  plan: FillPlan,
  more: MoreChanges | null = null,
  faces: MachineFonts | null = null,
): Built | FillRefused {
  const { doc } = base;
  const terminals = terminalFields(doc);
  const widgets = new Map(terminals.map((t) => [t.ref, t.widgets]));
  const flags = new Map(terminals.map((t) => [t.ref, t.flags]));
  // A form a signature covers or an XFA layer draws keeps its fields' flags and its /AcroForm: only a plain form's box
  // is set to wrap, and only a plain form loses /NeedAppearances.
  const mayWrap = base.model.signatures.length === 0 && plan.x.read.layer.kind === "none";
  const uses = normalUses(doc, [...widgets.values()].flat());
  const edits = new Edits();
  const drawn: Drawn = {
    changes: [],
    fonts: new Set(),
    cut: new Map(),
    resized: new Map(),
    wrapped: new Map(),
    widened: new Map(),
    belowPrinted: new Map(),
    underPrint: new Set(),
    overRules: new Set(),
    looks: new Set(),
  };
  const lent = faces === null ? null : new Lent(doc, faces, drawn.changes);
  const fontOf: FontOf = (widget, d) => {
    const own = drawFont(doc, widget.look.fontName);
    return lent === null ? own : lent.font(own, widget.look.fontName, wordsOf(d));
  };
  const shown = new Map<AnchorId, FieldDrawn>();
  const restored: PdfApplied["restored"][number][] = [];
  for (const w of plan.writes.values()) {
    valueEdits(doc, edits, w);
    stateEdits(doc, edits, w, widgets.get(w.field.ref) ?? [], drawn.changes);
    const may = { may: mayWrap, flags: flags.get(w.field.ref) ?? 0 };
    const fit = fitEdits(doc, base.model, edits, drawn, w, may, fontOf);
    const back = restoreEdits(doc, base.model, edits, w, { ...may, fit });
    if (back !== null) restored.push({ anchor: w.field.anchor, ...back });
    drawEdits(doc, edits, w, uses, drawn, fit, base.model, fontOf);
    const first = w.field.widgets[0];
    if (w.drawing !== null && first !== undefined) {
      const field = fit.wraps ? wrapping(w.field) : w.field;
      shown.set(w.field.anchor, { field, widget: drawnAs(first, fit), drawing: w.drawing });
    }
  }
  if (lent?.finish() === false)
    return refused({ code: "core_fault", guard: "post_write_check", id: "a typeface at hand cannot be taken apart" });
  const datasets = splicedDatasets(doc, plan.x, plan.nodes);
  if (datasets !== null && "failed" in datasets)
    return refused({
      code: "xfa_unbound",
      fields: plan.nodes.flatMap((n) => n.anchor ?? []),
      why: datasets.failed,
    });
  const out = plan.xfaOut ? xfaOutChanges(doc) : [];
  const written = [
    ...drawn.changes,
    ...edits.changes(doc),
    ...(datasets === null
      ? []
      : [{ ref: datasets.ref, value: datasets.value, why: "datasets" as const }]),
    ...out,
  ];
  const fresh = written.filter((c) => c.ref === "new").length;
  const viewers = { may: mayWrap, drawn: drawn.looks, fresh };
  const own = [...written, ...forDrawingViewers(doc, plan, base.model.form, viewers)];
  const extra = more?.(own.filter((c) => c.ref === "new").length, shown) ?? {
    changes: [],
    notes: [],
  };
  if (typeof extra === "string")
    return refused({ code: "core_fault", guard: "post_write_check", id: `notes: ${extra}` });
  const changes = [...own, ...extra.changes];
  const { bytes, added } = doc.append(changes);
  return {
    ok: true,
    bytes,
    changes,
    added,
    effect: { ...effectOf(base, plan, changes), notes: extra.notes },
    drawnIn: [...drawn.fonts],
    cut: [...drawn.cut].map(([anchor, what]) => ({ anchor, what })),
    resized: [...drawn.resized].map(([anchor, r]) => ({ anchor, ...r })),
    wrapped: [...drawn.wrapped].map(([anchor, r]) => ({ anchor, ...r })),
    widened: [...drawn.widened].map(([anchor, r]) => ({ anchor, ...r })),
    restored,
    belowPrinted: [...drawn.belowPrinted].map(([anchor, r]) => ({ anchor, ...r })),
    underPrint: [...drawn.underPrint],
    overRules: [...drawn.overRules],
  };
}
