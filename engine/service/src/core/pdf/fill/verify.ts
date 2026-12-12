// The effect guard for a PDF: the six checks after each write, the first that fails named as core_fault's id,
// so nothing is written. 1 prefix, 2 named_objects and 6 xref are core/pdf/objects' checks; 3 readers loads the new
// bytes cold in PDFium and PDF.js and reads each written value; 4 appearance decodes each stream the write drew
// through its font and holds it to the value as the format shows it, one character per cell for a comb, and holds a
// box turned on to a look that draws its mark with its own resources; 5 second_layer reads each written datasets node.
import type {
  FieldModel,
  PdfEffect,
  PdfEffectDiff,
  PdfEngine,
  SecondReader,
} from "@agentic-office/contracts";
import type { AnchorId, ObjRef } from "@agentic-office/types";
import {
  checkNamedObjects,
  checkPrefix,
  checkXref,
  dictOf,
  newRef,
  openObjects,
  refOf,
  type ObjectCheck,
  type ObjectDoc,
} from "../objects/index.ts";
import { xfaSources } from "../form/index.ts";
import { at, nameText } from "../read/index.ts";
import { drawingProblem, drawnRuns } from "./decode.ts";
import { fontFrom } from "./fonts.ts";
import { lookProblem } from "./states.ts";
import type { FillBase } from "./types.ts";
import { datasetsValues } from "./xfa.ts";

export interface PdfReaders {
  readonly pdfium: PdfEngine;
  readonly pdfjs: SecondReader;
}
export interface Verified {
  /** The first check that failed, or null. */
  readonly diff: PdfEffectDiff | null;
  /** How many written values each reader read back, of how many. */
  readonly readBack: { readonly pdfium: number; readonly pdfjs: number; readonly of: number };
}

const DEADLINE_MS = 20_000;
type Field = PdfEffect["fields"][number];

const diffOf = (c: ObjectCheck): PdfEffectDiff | null =>
  c.ok ? null : { check: c.check, ref: c.ref, detail: c.detail };

/** What a reader reads for a field the write left as `w` says. */
function expected(f: FieldModel, w: Field): readonly string[] {
  const stored = w.stored ?? "";
  if (f.kind === "checkbox" || f.kind === "radio") {
    const state = stored === "" ? "Off" : stored.replace(/^\//u, "");
    return [state, nameText(state)];
  }
  if (f.kind === "combo" || f.kind === "list") {
    const first = stored.split("\n")[0] ?? "";
    return [first, f.choices.find((c) => c.export === first)?.shown ?? first];
  }
  return [stored];
}

async function readers(
  base: FillBase,
  next: ObjectDoc,
  effect: PdfEffect,
  r: PdfReaders,
): Promise<{ diff: PdfEffectDiff | null; readBack: Verified["readBack"] }> {
  const fields = new Map((base.model.form?.fields ?? []).map((f) => [f.anchor, f]));
  const checked = effect.fields.flatMap((w) => {
    const f = fields.get(w.anchor);
    return f === undefined || !f.readersAgree ? [] : [{ f, w }];
  });
  const engine = await r.pdfium.open(next.plain, DEADLINE_MS);
  if ("refused" in engine)
    return {
      diff: {
        check: "readers",
        ref: null,
        detail: `PDFium refused the new bytes: ${engine.refused}`,
      },
      readBack: { pdfium: 0, pdfjs: 0, of: checked.length },
    };
  try {
    // A reader may hand a line break back as CR, LF or both.
    const lines = (s: string | undefined): string | null => s?.replace(/\r\n?/gu, "\n") ?? null;
    const pdfium = new Map((await engine.formFields()).map((x) => [x.fullName, x.value]));
    const pdfjs = new Map(
      (await r.pdfjs.read(next.plain, DEADLINE_MS)).fields.map((x) => [x.fullName, x.value]),
    );
    let a = 0;
    let b = 0;
    let diff: PdfEffectDiff | null = null;
    for (const { f, w } of checked) {
      const want = expected(f, w).map((x) => x.replace(/\r\n?/gu, "\n"));
      const one = lines(pdfium.get(f.fullName));
      const two = lines(pdfjs.get(f.fullName));
      if (one !== null && want.includes(one)) a++;
      if (two !== null && want.includes(two)) b++;
      if (
        diff === null &&
        (one === null || !want.includes(one) || two === null || !want.includes(two))
      )
        diff = {
          check: "readers",
          ref: f.ref,
          detail: `{${f.anchor}} reads "${one ?? "nothing"}" in PDFium and "${two ?? "nothing"}" in PDF.js, not "${want[0] ?? ""}"`,
        };
    }
    return { diff, readBack: { pdfium: a, pdfjs: b, of: checked.length } };
  } finally {
    engine.close();
  }
}

/** The fonts a stream's own /Resources name. */
const fontsOf = (doc: ObjectDoc, stream: ObjRef) => (name: string) =>
  fontFrom(
    doc,
    name,
    dictOf(at(doc, at(doc, { t: "ref", v: stream }, "Resources"), "Font"))?.get(name) ?? null,
  );

function widgetProblem(
  next: ObjectDoc,
  f: FieldModel,
  w: Field,
  widget: FieldModel["widgets"][number],
): string | null {
  const n = refOf(dictOf(at(next, { t: "ref", v: widget.ref }, "AP"))?.get("N"));
  const data = n === null ? null : next.decoded(n);
  if (n === null || !(data instanceof Uint8Array))
    return `widget ${widget.ref} has no normal appearance to read`;
  const runs = drawnRuns(data, fontsOf(next, n));
  if (f.kind === "list") {
    const missing = w.shown
      .split("\n")
      .filter((row) => row !== "" && !runs.some((x) => x.text === row));
    return missing.length === 0
      ? null
      : `the list's appearance does not draw ${JSON.stringify(missing[0])}`;
  }
  const [x0, , x1] = widget.box;
  const width =
    widget.look.rotate === 90 || widget.look.rotate === 270
      ? Math.abs(widget.box[3] - widget.box[1])
      : Math.abs(x1 - x0);
  const cells =
    f.flags.comb && f.maxLen !== null && f.maxLen > 0
      ? { width: width / f.maxLen, count: f.maxLen }
      : null;
  return drawingProblem(runs, w.shown, cells);
}

/** A box or radio button the write turned on: the look of the state its widget shows draws its mark by itself. */
function boxProblem(next: ObjectDoc, widget: ObjRef): string | null {
  const as = at(next, { t: "ref", v: widget }, "AS");
  const state = as?.t === "name" ? as.v : "Off";
  const look = refOf(dictOf(at(next, at(next, { t: "ref", v: widget }, "AP"), "N"))?.get(state));
  if (state === "Off" || look === null) return null;
  const problem = lookProblem(next, look);
  return problem === null ? null : `the look of its state /${state} ${problem}`;
}

function appearanceCheck(base: FillBase, next: ObjectDoc, effect: PdfEffect): PdfEffectDiff | null {
  const fields = new Map<AnchorId, FieldModel>(
    (base.model.form?.fields ?? []).map((f) => [f.anchor, f]),
  );
  for (const w of effect.fields) {
    const f = fields.get(w.anchor);
    if (f === undefined) continue;
    const box = f.kind === "checkbox" || f.kind === "radio";
    if (!box && f.kind !== "text" && f.kind !== "combo" && f.kind !== "list") continue;
    for (const widget of f.widgets) {
      const problem = box ? boxProblem(next, widget.ref) : widgetProblem(next, f, w, widget);
      if (problem !== null)
        return { check: "appearance", ref: widget.ref, detail: `{${f.anchor}}: ${problem}` };
    }
  }
  return null;
}

function secondLayer(next: ObjectDoc, effect: PdfEffect): PdfEffectDiff | null {
  if (effect.objects.some((o) => o.why === "xfa_out"))
    return xfaSources(next) === null
      ? null
      : {
          check: "second_layer",
          ref: null,
          detail: "the XFA layer the update takes out reads back",
        };
  if (effect.nodes.length === 0) return null;
  const held = datasetsValues(
    next,
    effect.nodes.map((n) => n.path),
  );
  if ("failed" in held) return { check: "second_layer", ref: null, detail: held.failed };
  for (const n of effect.nodes) {
    const value = held.get(n.path) ?? null;
    if (value !== n.value)
      return {
        check: "second_layer",
        ref: null,
        detail: `${n.path} holds ${JSON.stringify(value)}, not ${JSON.stringify(n.value)}`,
      };
  }
  return null;
}

/** The six checks on the new bytes, in order; the first failure ends them. */
export async function verifyPdfEffect(
  base: FillBase,
  bytes: Uint8Array,
  effect: PdfEffect,
  r: PdfReaders,
): Promise<Verified> {
  const none = { pdfium: 0, pdfjs: 0, of: effect.fields.length };
  const prefix = diffOf(checkPrefix(base.doc.bytes, bytes));
  if (prefix !== null) return { diff: prefix, readBack: none };
  const opened = await openObjects(bytes);
  if (!opened.ok)
    return {
      diff: {
        check: "xref",
        ref: null,
        detail: `the new bytes do not open: ${JSON.stringify(opened.refusal)}`,
      },
      readBack: none,
    };
  const next = opened.doc;
  let k = 0;
  const added = effect.objects.flatMap((o) => (o.ref === "new" ? [newRef(base.doc, k++)] : []));
  const named = diffOf(
    checkNamedObjects(base.doc, next, effect.objects, added, base.model.formSizes),
  );
  if (named !== null) return { diff: named, readBack: none };
  const read = await readers(base, next, effect, r).catch((error: unknown) => ({
    diff: { check: "readers" as const, ref: null, detail: `a reader failed: ${String(error)}` },
    readBack: none,
  }));
  if (read.diff !== null) return read;
  const diff =
    appearanceCheck(base, next, effect) ??
    secondLayer(next, effect) ??
    diffOf(checkXref(base.doc, next));
  return { diff, readBack: read.readBack };
}
