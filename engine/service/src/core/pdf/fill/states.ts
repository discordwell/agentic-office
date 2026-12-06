// A box written with one on-state. PDFium and PDFKit tick a box only under the first state besides Off that its /AP
// /N names, each in its own order, and draw nothing for the others. A widget whose /N also names a look that draws
// nothing (a sheet's "☐" beside "☒", with no Off) is written with that look named Off, or without it where Off is
// there already, so every viewer reads and draws the state the write sets.
import type { ObjRef } from "@agentic-office/types";
import { blankOnStates } from "../form/widgets.ts";
import { dictOf, refOf, type ObjectDoc, type PdfDict, type PdfValue } from "../objects/index.ts";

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
