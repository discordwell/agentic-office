// How a mark looks, read from its annotation: its colour, and whether it is a picture.
import { colorOf, parseDa } from "@agentic-office/service/core/pdf/form";
import { dictOf, type ObjectDoc, type PdfValue } from "@agentic-office/service/core/pdf/objects";
import { at, nameAt, numbers, textAt } from "@agentic-office/service/core/pdf/read";
import type { ObjRef } from "@agentic-office/types";

/** The colour of a mark's words, line or area; null where the file names none. */
export function colourOf(doc: ObjectDoc, ref: ObjRef): string | null {
  const mark: PdfValue = { t: "ref", v: ref };
  const da = nameAt(doc, mark, "Subtype") === "FreeText" ? textAt(doc, mark, "DA") : null;
  if (da !== null) return parseDa(da).color;
  const c = numbers(doc, at(doc, mark, "C"));
  return c === null ? null : colorOf(c);
}

/** What a stamp is: a tick of ao's, a picture where its drawing is one with no words, else a stamp. */
export function stampKind(doc: ObjectDoc, ref: ObjRef): "tick" | "picture" | "stamp" {
  const name = nameAt(doc, { t: "ref", v: ref }, "Name");
  if (name === "AOTick" || name === "AOCross") return "tick";
  return isPicture(doc, ref) ? "picture" : "stamp";
}

/** Whether a stamp's drawing is of a picture and no words. */
function isPicture(doc: ObjectDoc, ref: ObjRef): boolean {
  const draws = (form: PdfValue | null, depth: number): { picture: boolean; words: boolean } => {
    const resources = at(doc, form, "Resources");
    const objects = depth > 4 ? [] : [...(dictOf(at(doc, resources, "XObject"))?.values() ?? [])];
    const inside = objects.filter((o) => nameAt(doc, o, "Subtype") === "Form").map((o) => draws(o, depth + 1));
    return {
      picture: objects.some((o) => nameAt(doc, o, "Subtype") === "Image") || inside.some((i) => i.picture),
      words: (dictOf(at(doc, resources, "Font"))?.size ?? 0) > 0 || inside.some((i) => i.words),
    };
  };
  const { picture, words } = draws(at(doc, at(doc, { t: "ref", v: ref }, "AP"), "N"), 0);
  return picture && !words;
}
