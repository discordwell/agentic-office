// A box written with one on-state. PDFium and PDFKit tick a box only under the first state besides Off that its /AP
// /N names, each in its own order, and draw nothing for the others. A widget whose /N also names a look that draws
// nothing (a sheet's "☐" beside "☒", with no Off) is written with that look named Off, or without it where Off is
// there already, so every viewer reads and draws the state the write sets. The look of the state set draws by itself:
// PDFKit, which Preview draws with, takes a look's fonts from its own /Resources only, never from the form's /DR, and
// draws no glyph whose font is not there (a ZapfDingbats tick, though NeedAppearances is true).
import type { WidgetModel } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { blankOnStates, opsOf, PAINTS } from "../form/widgets.ts";
import {
  dictOf,
  pdfDict,
  refOf,
  type ObjectDoc,
  type PdfDict,
  type PdfValue,
} from "../objects/index.ts";
import { latin1Bytes } from "../objects/syntax.ts";
import { at, catalogOf } from "../read/index.ts";
import { numbers } from "../read/values.ts";
import { chrome, formLook, frame, num } from "./appearance.ts";

/** One key of one object set to a value, or taken out with null. */
export interface KeySet {
  readonly ref: ObjRef;
  readonly key: string;
  readonly value: PdfValue | null;
}

/** The looks with each blank state named Off, or taken out when Off is there. */
function offNamed(looks: PdfDict, blank: readonly string[]): Map<string, PdfValue> {
  const next = new Map(looks);
  for (const k of blank) {
    const look = next.get(k);
    next.delete(k);
    if (!next.has("Off") && look !== undefined) next.set("Off", look);
  }
  return next;
}

/** The key sets that turn one held looks dictionary (/N or /D, by its own object) into `next`. */
function keySets(ref: ObjRef, looks: PdfDict, next: ReadonlyMap<string, PdfValue>): KeySet[] {
  return [
    ...[...looks.keys()].filter((k) => !next.has(k)).map((key) => ({ ref, key, value: null })),
    ...[...next]
      .filter(([k, v]) => looks.get(k) !== v)
      .map(([key, value]) => ({ ref, key, value })),
  ];
}

/** The key sets that leave the widget's /N and /D naming its looks that draw nothing Off; none when it has none. */
export function blankLooksOff(doc: ObjectDoc, widget: ObjRef): KeySet[] {
  const blank = blankOnStates(doc, widget);
  const apRaw = dictOf(doc.get(widget))?.get("AP") ?? null;
  const apRef = refOf(apRaw);
  const ap = dictOf(apRef === null ? apRaw : doc.get(apRef));
  if (blank.length === 0 || ap === null) return [];
  const sets: KeySet[] = [];
  const inline = new Map(ap);
  for (const key of ["N", "D"]) {
    const raw = ap.get(key) ?? null;
    const ref = refOf(raw);
    const looks = dictOf(ref === null ? raw : doc.get(ref));
    if (looks === null || ![...looks.keys()].some((k) => blank.includes(k))) continue;
    const next = offNamed(looks, blank);
    if (ref !== null) sets.push(...keySets(ref, looks, next));
    else inline.set(key, { t: "dict", v: next });
  }
  const changed = ["N", "D"].filter((k) => inline.get(k) !== ap.get(k));
  if (changed.length === 0) return sets;
  if (apRef !== null)
    return [
      ...sets,
      ...changed.map((key) => ({ ref: apRef, key, value: inline.get(key) ?? null })),
    ];
  return [...sets, { ref: widget, key: "AP", value: { t: "dict", v: inline } }];
}

/** The fonts a drawing sets with Tf, by their names in its resources. */
const fontsNamed = (ops: string): string[] => [
  ...new Set(
    [...ops.matchAll(/\/([^\s/[\]()<>{}%]+)\s+[-+]?(?:\d+\.?\d*|\.\d+)\s+Tf(?=\s|$)/gu)].map(
      (m) => m[1] ?? "",
    ),
  ),
];

/** The look the widget's /AP /N names for `state`, by its object. */
const lookOf = (doc: ObjectDoc, widget: ObjRef, state: string): ObjRef | null =>
  refOf(dictOf(at(doc, at(doc, { t: "ref", v: widget }, "AP"), "N"))?.get(state) ?? null);

/** The fonts a look names that its own /Resources lack; null when it draws nothing. One not decoded lacks none. */
function lacking(doc: ObjectDoc, look: ObjRef): string[] | null {
  const data = doc.decoded(look);
  if (!(data instanceof Uint8Array)) return [];
  const ops = opsOf(data);
  if (!PAINTS.test(ops)) return null;
  const own = dictOf(at(doc, at(doc, { t: "ref", v: look }, "Resources"), "Font"));
  return fontsNamed(ops).filter((name) => own?.has(name) !== true);
}

/** Why a box's look of an on state draws no mark by itself, or null when it does. */
export function lookProblem(doc: ObjectDoc, look: ObjRef): string | null {
  const lacks = lacking(doc, look);
  if (lacks === null) return "draws nothing";
  if (lacks.length === 0) return null;
  return `draws with /${lacks.join(", /")}, which its own /Resources lack`;
}

/** A tick, or a radio button's dot, in the middle of `box` [x0 y0 x1 y1], 0.7 of its shorter side. */
function markDrawn(box: readonly number[], dot: boolean): string {
  const [x0 = 0, y0 = 0, x1 = 0, y1 = 0] = box;
  const s = Math.min(x1 - x0, y1 - y0) * 0.7;
  const [cx, cy] = [(x0 + x1) / 2, (y0 + y1) / 2];
  const p = (fx: number, fy: number): string =>
    `${num(cx + (fx - 0.5) * s)} ${num(cy + (fy - 0.5) * s)}`;
  if (!dot)
    return `q 0 G ${num(s * 0.14)} w 1 J 1 j ${p(0.05, 0.5)} m ${p(0.38, 0.12)} l ${p(0.95, 0.9)} l S Q`;
  // A circle of four Bézier quarters, k the control points' share of the radius.
  const k = 0.5523;
  const [r, l, h] = [0.85, 0.15, 0.35 * k];
  return `q 0 g ${p(r, 0.5)} m ${p(r, 0.5 + h)} ${p(0.5 + h, r)} ${p(0.5, r)} c ${p(0.5 - h, r)} ${p(l, 0.5 + h)} ${p(l, 0.5)} c ${p(l, 0.5 - h)} ${p(0.5 - h, l)} ${p(0.5, l)} c ${p(0.5 + h, l)} ${p(r, 0.5 - h)} ${p(r, 0.5)} c f Q`;
}

/**
 * A new version of the look the widget's /AP /N names for `state` that draws by itself, or null when it does already
 * or the widget has none: the fonts it names from the form's /DR put in its own /Resources; where the form has none of
 * them, or the look of an on state draws nothing, a tick (a dot for a radio button) drawn as a path in its place. An
 * Off look that cannot be mended is left: an unticked box shows no mark.
 */
export function selfDrawn(
  doc: ObjectDoc,
  widget: ObjRef,
  state: string,
  dot: boolean,
): { readonly ref: ObjRef; readonly value: PdfValue } | null {
  const ref = lookOf(doc, widget, state);
  const look = ref === null ? null : doc.get(ref);
  if (ref === null || look?.t !== "stream" || lookProblem(doc, ref) === null) return null;
  const lacks = lacking(doc, ref);
  const dr = dictOf(at(doc, at(doc, at(doc, catalogOf(doc), "AcroForm"), "DR"), "Font"));
  const found = (lacks ?? []).flatMap((name) => {
    const font = dr?.get(name);
    return font === undefined ? [] : [[name, font] as const];
  });
  if (lacks !== null && found.length === lacks.length) {
    const own = at(doc, look, "Resources");
    const fonts = new Map([...(dictOf(at(doc, own, "Font")) ?? []), ...found]);
    const resources = new Map(dictOf(own) ?? []).set("Font", { t: "dict", v: fonts });
    const dict = new Map(look.v.dict).set("Resources", { t: "dict", v: resources });
    return { ref, value: { t: "stream", v: { dict, raw: look.v.raw } } };
  }
  if (state === "Off") return null;
  const box = numbers(doc, at(doc, look, "BBox")) ?? [0, 0, 10, 10];
  const kept = [...look.v.dict].filter(
    ([k]) => !["Filter", "DecodeParms", "Length", "Resources"].includes(k),
  );
  const raw = latin1Bytes(markDrawn(box, dot));
  return { ref, value: { t: "stream", v: { dict: new Map(kept), raw } } };
}

/**
 * The looks of a widget that has none for its states (ISO 32000-1 12.5.5, 12.7.4.2.3): its on state's draws a tick (a
 * dot for a radio button) over /MK's background and border, its Off look those alone, so a viewer shows the state the
 * save sets without drawing the box itself.
 */
export function stateLooks(
  doc: ObjectDoc,
  widget: PdfValue | null,
  w: WidgetModel,
  dot: boolean,
): { readonly on: PdfValue; readonly off: PdfValue } {
  const { box, matrix } = frame(w);
  const under = chrome(doc, widget, w, box);
  const look = (ops: readonly string[]): PdfValue =>
    formLook(box, matrix, pdfDict([]), ops.join("\n"));
  return { on: look([...under, markDrawn([0, 0, box.w, box.h], dot)]), off: look(under) };
}
