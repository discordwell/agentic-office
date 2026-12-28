import type { FieldModel, PdfViewSwitches, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { NO_TEMPLATE_FIELD } from "../form/index.ts";
import type { ObjectDoc } from "../objects/index.ts";
import { viewName } from "../projection/index.ts";
import type { MachineFonts } from "../print/shelf.ts";
import type { PdfModel } from "../read/index.ts";
import type { Drawing } from "./appearance.ts";
import { expectMatches, shownNow, storedOf } from "./expect.ts";
import { drawFont } from "./fonts.ts";
import { canDraw, wordsOf } from "./lend.ts";
import {
  refused,
  sameStored,
  storedText,
  isBlank,
  isEmpty,
  type FillCall,
  type FillRefused,
  type FillStep,
  type Stored,
} from "./types.ts";
import { unfillable, valueFor, type Reading, type Valued } from "./values.ts";
import { nodeValue, type XfaContext } from "./xfa.ts";

export interface ItemContext {
  readonly doc: ObjectDoc;
  readonly model: PdfModel;
  readonly view: PdfViewSwitches;
  readonly call: FillCall;
  /** PDFium's reading of each field at open, by full name; null when the caller has none. */
  readonly pdfium: ReadonlyMap<string, string> | null;
  readonly faces: MachineFonts | null;
  readonly x: XfaContext;
  readonly fields: ReadonlyMap<AnchorId, FieldModel>;
  /** The field's value in the draft: the base's, or what an earlier fill of the turn left. */
  readonly now: (f: FieldModel) => Stored;
}
export interface NodeOf {
  readonly path: string;
  readonly value: string;
  readonly node: number | null;
}
export interface PlannedItem {
  readonly ok: true;
  readonly index: number;
  readonly step: FillStep;
  readonly field: FieldModel;
  readonly value: Valued;
  readonly before: Stored;
  readonly skipped: boolean;
  readonly node: NodeOf | null;
}

/** A reading as the whole call with this item's value changed, so the next call is a copy. */
function readingOf(call: FillCall, index: number, anchor: AnchorId): (value: string) => Reading {
  return (value) => {
    const items = call.input?.["fields"];
    if (!Array.isArray(items) || index >= items.length)
      return { tool: "pdf.fill", input: { base: call.base, fields: [{ field: anchor, value }] } };
    const fields = items.map((x: unknown, i) =>
      i === index && typeof x === "object" && x !== null ? { ...x, value } : x,
    );
    return { tool: "pdf.fill", input: { ...call.input, fields } };
  };
}

/** The field's bars that no value lifts. */
export function barred(cx: ItemContext, f: FieldModel): RefusalReason | null {
  const label = viewName(f, cx.view);
  const kind = unfillable(f, label);
  if (kind !== null) return kind;
  const by = f.lockedBy[0];
  if (by !== undefined)
    return {
      code: "field_locked",
      field: f.anchor,
      by,
      signer: cx.model.signatures.find((s) => s.key === by)?.signer ?? null,
    };
  // A field no template field names has no place in the XFA data: written in the AcroForm layer and named.
  if (f.xfaNode.kind === "unresolved" && f.xfaNode.why !== NO_TEMPLATE_FIELD)
    return { code: "xfa_unbound", fields: [f.anchor], why: f.xfaNode.why };
  if (!f.readersAgree)
    return {
      code: "readers_disagree",
      field: f.anchor,
      pdfium:
        cx.pdfium?.get(f.fullName) ?? "no value: PDFium's form layer does not list this field",
      objects: storedText(storedOf(f)),
    };
  return null;
}

function expectProblem(
  cx: ItemContext,
  f: FieldModel,
  now: Stored,
  expect: string | boolean | null,
): RefusalReason | null {
  const label = viewName(f, cx.view);
  const shown = shownNow(f, now, cx.model, cx.view);
  if (expect === null)
    return isBlank(now) ? null : { code: "expect_needed", field: f.anchor, label, now: shown };
  if (expectMatches(f, now, expect, cx.model, cx.view)) return null;
  const holders = [...cx.fields.values()].filter(
    (g) =>
      g.anchor !== f.anchor &&
      !isEmpty(cx.now(g)) &&
      expectMatches(g, cx.now(g), expect, cx.model, cx.view),
  );
  return {
    code: "field_value_mismatch",
    target: f.anchor,
    label,
    expect: String(expect),
    now: shown,
    holders: holders.map((g) => ({ anchor: g.anchor, label: viewName(g, cx.view) })),
  };
}

/** The characters of what a widget draws that its /DA font cannot draw. */
export function glyphProblem(
  cx: ItemContext,
  f: FieldModel,
  drawing: Drawing | null,
  sent: string,
): RefusalReason | null {
  if (drawing === null) return null;
  const texts = wordsOf(drawing);
  for (const w of f.widgets) {
    if (cx.faces !== null && canDraw(cx.doc, w.look.fontName, texts, cx.faces)) continue;
    const font = drawFont(cx.doc, w.look.fontName);
    const missing =
      font === null ? Array.from(texts.join("")) : texts.flatMap((t) => font.encode(t).missing);
    const chars = [...new Set(missing.filter((c) => c.trim() !== ""))];
    if (chars.length > 0)
      return {
        code: "font_lacks_characters",
        target: f.anchor,
        label: viewName(f, cx.view),
        font: w.look.fontName === "" ? "no font" : w.look.fontName,
        chars,
        sent,
      };
  }
  return null;
}

function nodeOf(cx: ItemContext, f: FieldModel, s: Stored): NodeOf | null {
  if (f.xfaNode.kind !== "bound") return null;
  const b = cx.x.read.bindings.get(f.anchor);
  const node = b?.kind === "bound" ? b.node : null;
  return { path: f.xfaNode.path, value: nodeValue(cx.x, f, s), node };
}

const sentOf = (step: FillStep): string => {
  const v = step.fill.value;
  if (v.t === "text") return v.text;
  if (v.t === "check") return String(v.on);
  return v.t === "choose" ? v.exports.join(", ") : "null";
};

/** One item planned against the draft, or why it is refused. `guard` false replays a live fill without its guards. */
export function planItem(
  cx: ItemContext,
  step: FillStep,
  index: number,
  guard: boolean,
): PlannedItem | FillRefused {
  const f = cx.fields.get(step.fill.field);
  if (f === undefined)
    return refused({ code: "field_not_found", given: step.fill.field, closest: [] }, index);
  if (guard) {
    const bar = barred(cx, f);
    if (bar !== null) return refused(bar, index);
  }
  const before = cx.now(f);
  const value = valueFor(
    f,
    { label: viewName(f, cx.view), reading: readingOf(cx.call, index, f.anchor) },
    step.fill.value,
  );
  const skipped = value.ok && sameStored(value.stored, before);
  if (guard && !skipped) {
    const wrong = expectProblem(cx, f, before, step.fill.expect);
    if (wrong !== null) return refused(wrong, index);
  }
  if (!value.ok) return refused(value.reason, index);
  const glyphs = guard && !skipped ? glyphProblem(cx, f, value.drawing, sentOf(step)) : null;
  if (glyphs !== null) return refused(glyphs, index);
  const node = skipped ? null : nodeOf(cx, f, value.stored);
  return { ok: true, index, step, field: f, value, before, skipped, node };
}
