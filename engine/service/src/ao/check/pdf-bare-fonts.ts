// The looks (/AP) of a PDF's form that set an answer or a tick in a font which neither they nor their page list. A
// viewer looks for it nowhere else, not in the form's own list (/DR) either: Poppler then draws nothing, and PDFium,
// MuPDF and Ghostscript set the letters in a font of their own, "4" for a tick (measured on Poppler 24.02). A form that
// asks for its fields to be drawn anew (/NeedAppearances) has none of it.
import type { FieldModel } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { nameRead } from "../../core/pdf/content/walk.ts";
import { opsOf } from "../../core/pdf/form/index.ts";
import { dictOf, nameOf, pdfRef, refOf, type ObjectDoc, type PdfValue } from "../../core/pdf/objects/index.ts";
import { at, pageTree, resolve } from "../../core/pdf/read/index.ts";
import { answerOf, type PdfRead } from "./pdf-things.ts";

export interface BareLook {
  readonly field: FieldModel;
  /** The font's name in the look. */
  readonly font: string;
  /** The sign that stands for a tick there, as a font of letters draws it; null for a field of words, "" for one of more signs. */
  readonly sign: string | null;
}

/** A font set, a way of drawing letters, or letters drawn. */
const SETS = /\/(\S+)\s+[-+.\d]+\s+Tf(?=\s|$)|([0-7])\s+Tr(?=\s|$)|(?:^|\s)(?:Tj|TJ|'|")(?=\s|$)/gu;
const UNSEEN = "3";
const SIGN = /\(([!-'*-[\]-~])\)\s*Tj/u;

/** The look an annotation shows: its one stream, or the one its state names; null for none. */
function shownLook(doc: ObjectDoc, annot: ObjRef): ObjRef | null {
  const n = dictOf(at(doc, pdfRef(annot), "AP"))?.get("N") ?? null;
  const looks = resolve(doc, n);
  return refOf(looks?.t === "dict" ? (dictOf(looks)?.get(nameOf(at(doc, pdfRef(annot), "AS")) ?? "") ?? null) : n);
}

/** The first font that a look shows letters in and does not hold, by its name, with the sign it draws; null for none. */
function unheld(doc: ObjectDoc, annot: ObjRef, page: PdfValue | null): { readonly font: string; readonly sign: string } | null {
  const look = shownLook(doc, annot);
  const data = look === null ? null : doc.decoded(look);
  if (look === null || !(data instanceof Uint8Array)) return null;
  const own = at(doc, pdfRef(look), "Resources");
  const holds = (from: PdfValue | null, name: string): boolean => dictOf(at(doc, from, "Font"))?.has(name) === true;
  let [font, mode]: [string | null, string] = [null, "0"];
  for (const [, named, drawn] of opsOf(data).matchAll(SETS)) {
    if (named !== undefined) font = nameRead(named);
    else if (drawn !== undefined) mode = drawn;
    else if (font !== null && mode !== UNSEEN && !holds(own, font) && !holds(page, font)) return { font, sign: SIGN.exec(new TextDecoder("latin1").decode(data))?.[1] ?? "" };
  }
  return null;
}

export function looksBare({ doc, model }: PdfRead): BareLook[] {
  if (model.form === null || model.form.needAppearances) return [];
  const pages = pageTree(doc);
  const listed = new Map(model.pages.map((p, i) => [p.key, pages[i]?.resources ?? null] as const));
  return model.form.fields.flatMap((field): BareLook[] => {
    const isTick = field.kind === "checkbox" || field.kind === "radio";
    if (!isTick && answerOf(field) === "") return [];
    for (const w of field.widgets) {
      const bare = w.visible === "yes" ? unheld(doc, w.ref, listed.get(w.page) ?? null) : null;
      if (bare !== null) return [{ field, font: bare.font, sign: isTick ? bare.sign : null }];
    }
    return [];
  });
}
