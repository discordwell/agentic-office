// What a copy of a PDF holds that no bring of notes carries: a person's signature drawn as a stamp, a note on a layer
// of the copy's, and, where the file has not the same, links, other kinds of annotation and form fields filled in. The
// document's own links and fields stand in both copies, so they are no news.
import type { FieldModel } from "@agentic-office/contracts";
import { at, textAt, nameAt } from "../read/values.ts";
import { NOTES, type Annot, type BringFile } from "./annots.ts";
import type { NoteLeft } from "./report.ts";

/** What a program that draws a person's signature calls it; a stamp that asks for one says so in its words. */
const SIGNATURE = /signature/iu;
const IS_ONE = /^(?:(?:digital|electronic) )?signature\.?$/iu;

/** Why one note of a kind a bring carries stays in its copy; null when it comes. */
export function staysWhy({ doc }: BringFile, a: Annot): "signature" | "layer" | null {
  if (at(doc, a.entry, "OC") !== null) return "layer";
  if (a.subtype !== "Stamp" && a.subtype !== "Ink") return null;
  const named = [textAt(doc, a.entry, "Subj"), nameAt(doc, a.entry, "Name"), a.nm];
  const signs = named.some((s) => s !== null && SIGNATURE.test(s)) || IS_ONE.test(a.text.trim());
  return signs ? "signature" : null;
}

const NEAR = 2;
const inFile = (file: readonly Annot[], a: Annot): boolean =>
  file.some(
    (m) =>
      m.page === a.page &&
      m.subtype === a.subtype &&
      m.box.every((x, i) => Math.abs(x - (a.box[i] ?? 0)) <= NEAR),
  );

/** The links and the annotations of other kinds the copy has and the file has not, a line each kind. */
export function otherKinds(copy: number, file: readonly Annot[], theirs: readonly Annot[]): NoteLeft[] {
  const more = theirs.filter(
    (a) => !NOTES.has(a.subtype) && a.subtype !== "Popup" && a.subtype !== "Widget" && !inFile(file, a),
  );
  return [...new Set(more.map((a) => a.subtype))].map((kind) => {
    const of = more.filter((a) => a.subtype === kind);
    const pages = [...new Set(of.map((a) => a.page + 1))];
    return { k: "kind", copy, kind, pages, n: of.length };
  });
}

const empty = (f: FieldModel): boolean =>
  f.value.v === "empty" ||
  (f.value.v === "text" && f.value.text === "") ||
  (f.value.v === "state" && !f.value.on) ||
  (f.value.v === "chosen" && f.value.exports.length === 0);

/** The form fields the copy has a value in that the file has not. */
export function filledFields(copy: number, file: BringFile, theirs: BringFile): NoteLeft[] {
  const mine = new Map((file.model.form?.fields ?? []).map((f) => [f.fullName, f]));
  const names = (theirs.model.form?.fields ?? []).flatMap((f) => {
    const own = mine.get(f.fullName);
    const same = own !== undefined && JSON.stringify(own.value) === JSON.stringify(f.value);
    return same || empty(f) ? [] : [f.fullName];
  });
  return names.length === 0 ? [] : [{ k: "fields", copy, names }];
}
