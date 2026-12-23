// The fields of a PDF's form that lost their boxes: a program that takes a page out, or a box off a page, leaves the
// field in the form with what it answered, which no viewer shows and a simple program reads.
import type { FieldModel } from "@agentic-office/contracts";
import { dictOf, refOf, refParts, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import { annotsOf } from "../../core/pdf/pages/page.ts";
import { isWidget, pageTree, resolve, terminalFields } from "../../core/pdf/read/index.ts";
import { answerOf, type PdfRead } from "./pdf-things.ts";

/** The boxes on a file's pages. */
function boxesOn(doc: ObjectDoc): Set<string> {
  const annots = pageTree(doc).flatMap((p) => annotsOf(doc, p));
  return new Set(annots.flatMap((a) => {
    const dict = dictOf(resolve(doc, a));
    return dict !== null && isWidget(dict) ? [refOf(a) ?? ""] : [];
  }));
}

/** The fields with no box on any page, by name, with the objects of each; null where a page has a box of no field, as a copy of one may be. */
function boxless(doc: ObjectDoc): Map<string, readonly number[]> | null {
  const [boxes, fields] = [boxesOn(doc), terminalFields(doc)];
  const known = new Set<string>(fields.flatMap((f) => f.widgets));
  if ([...boxes].some((b) => !known.has(b))) return null;
  return new Map(fields.filter((f) => !f.widgets.some((w) => boxes.has(w))).map((f) => [f.fullName, [...new Set([f.ref, ...f.widgets])].map((r) => refParts(r).num)]));
}

/** The fields of the new file that had a box in the old one and have none now, with their objects. */
export function lostBoxes(was: PdfRead, now: PdfRead): { readonly field: FieldModel; readonly objects: readonly number[] }[] {
  const off = boxless(now.doc);
  if (off === null || off.size === 0) return [];
  const [had, never] = [new Set(terminalFields(was.doc).map((f) => f.fullName)), boxless(was.doc)];
  return (now.model.form?.fields ?? []).flatMap((field) => {
    const objects = off.get(field.fullName);
    return objects === undefined || never === null || never.has(field.fullName) || !had.has(field.fullName) ? [] : [{ field, objects }];
  });
}

/** What such fields still answer, a tick aside, and the objects that hold it. */
export function answersLeft(was: PdfRead, now: PdfRead): { readonly words: string; readonly objects: readonly number[] }[] {
  return lostBoxes(was, now).flatMap(({ field, objects }) => (field.value.v === "state" || answerOf(field) === "" ? [] : [{ words: answerOf(field), objects }]));
}
