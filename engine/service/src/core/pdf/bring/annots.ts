// A PDF's annotations as a bring between two copies of it reads them: every entry of each page's /Annots, one written
// straight into the page too, with what tells one note in two copies: its name, author, words and box.
import type { ObjRef, PdfBox } from "@agentic-office/types";
import { refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { annotsOf as entriesOf } from "../pages/page.ts";
import { pageTree, type PdfModel } from "../read/index.ts";
import { boxOf } from "../read/pages.ts";
import { at, nameAt, resolve, textAt } from "../read/values.ts";

/** A copy of the file, or the file itself, as the bring takes it. */
export interface BringFile {
  readonly name: string;
  readonly doc: ObjectDoc;
  readonly model: PdfModel;
}

export interface Annot {
  /** Its entry in the page's /Annots: a reference, or the dictionary itself. */
  readonly entry: PdfValue;
  readonly ref: ObjRef | null;
  /** From 0. */
  readonly page: number;
  readonly subtype: string;
  readonly nm: string | null;
  /** Who /T names, "" for none. */
  readonly author: string;
  readonly text: string;
  readonly box: PdfBox;
  /** The page's words it marks or lies on. */
  readonly on: string;
  /** The note it answers, /IRT. */
  readonly answers: ObjRef | null;
  /** It makes one change with the note it answers (/RT /Group), or sets that note's review state (/StateModel). */
  readonly partOf: "group" | "state" | null;
}

/** The kinds a person makes on a page (ISO 32000-1 12.5.6): what a bring carries. */
export const NOTES: ReadonlySet<string> = new Set([
  "Text",
  "FreeText",
  "Highlight",
  "Underline",
  "StrikeOut",
  "Squiggly",
  "Caret",
  "Ink",
  "Square",
  "Circle",
  "Line",
  "Polygon",
  "PolyLine",
  "Stamp",
  "FileAttachment",
  "Redact",
]);

/** An exporter that keeps a comment's date writes it into /T after the name: `Name, 09/10/26, `. */
const DATED = /,\s*\d{1,4}[./-]\d{1,2}[./-]\d{1,4}[\s,]*$/u;
const authorOf = (t: string): string =>
  t.replace(/\s*[\n\r]+\s*/gu, " ").replace(DATED, "").trim();

/** Every annotation of every page, in its page's order. */
export function annotsIn({ doc, model }: BringFile): Annot[] {
  const on = new Map(model.notes.map((n) => [n.ref, n.on?.quoted ?? ""]));
  return pageTree(doc).flatMap((node, page) =>
    entriesOf(doc, node).flatMap((entry): Annot[] => {
      const v = resolve(doc, entry);
      const subtype = nameAt(doc, v, "Subtype");
      if (subtype === null) return [];
      const ref = refOf(entry);
      const answers = v?.t === "dict" ? refOf(v.v.get("IRT")) : null;
      const group = nameAt(doc, v, "RT") === "Group";
      return [
        {
          entry,
          ref,
          page,
          subtype,
          nm: textAt(doc, v, "NM"),
          author: authorOf(textAt(doc, v, "T") ?? ""),
          text: textAt(doc, v, "Contents") ?? "",
          box: boxOf(doc, at(doc, v, "Rect")) ?? [0, 0, 0, 0],
          on: ref === null ? "" : (on.get(ref) ?? ""),
          answers,
          partOf: answers === null ? null : at(doc, v, "StateModel") !== null ? "state" : group ? "group" : null,
        },
      ];
    }),
  );
}

/** Two boxes at most this far apart on each side are one place: a viewer that saves a note again may round its box. */
const NEAR = 2;

const samePlace = (a: Annot, b: Annot): boolean =>
  a.box.every((x, i) => Math.abs(x - (b.box[i] ?? 0)) <= NEAR);

/**
 * Whether two annotations of one page are one note in two copies: of one kind and author, with one /NM and the same
 * words or place, as one of the two may have been changed; or with the same words at the same place. One /NM alone is
 * not enough: a program that names its notes afresh in each file gives two notes of two copies one name.
 */
export function sameNote(a: Annot, b: Annot): boolean {
  if (a.page !== b.page || a.subtype !== b.subtype || a.author !== b.author) return false;
  const [words, place] = [a.text === b.text, samePlace(a, b)];
  return a.nm !== null && a.nm === b.nm ? words || place : words && place;
}
