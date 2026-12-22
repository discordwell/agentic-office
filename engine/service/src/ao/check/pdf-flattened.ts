// A form flattened on purpose: its answers stand printed on the page and none of its fields is left. Nothing a person
// would miss is gone then. Fields that went with their answers, or that a program left half there, are.
import type { FieldModel } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { dictOf, nameOf } from "../../core/pdf/objects/index.ts";
import { annotsOf } from "../../core/pdf/pages/page.ts";
import { at, pageTree, resolve, type PageModel } from "../../core/pdf/read/index.ts";
import { answerOf, under, type PdfRead } from "./pdf-things.ts";

const inside = (p: PageModel, box: Rect): string => p.lines.map((l) => under(l, box)).join("").replace(/\s+/gu, "");

/** Whether a field's box is still on a page, listed in a form or not. */
const boxLeft = ({ doc }: PdfRead): boolean =>
  pageTree(doc).some((page) => annotsOf(doc, page).some((a) => dictOf(resolve(doc, a)) !== null && nameOf(at(doc, resolve(doc, a), "Subtype")) === "Widget"));

/** `to`: the page of the new file each of the old one is. */
export function flattened(was: PdfRead, now: PdfRead, to: ReadonlyMap<PageModel, PageModel>): boolean {
  const fields = (was.model.form?.fields ?? []).filter((f) => f.kind !== "signature");
  if (fields.length === 0 || (now.model.form?.fields ?? []).length > 0 || boxLeft(now)) return false;
  const pages = new Map(was.model.pages.map((p) => [p.key, p] as const));
  /** Whether words stand in one of a field's boxes that the page itself did not print there. */
  const printed = (f: FieldModel): boolean =>
    f.widgets.some((w) => {
      const old = pages.get(w.page);
      const page = old === undefined ? undefined : to.get(old);
      if (old === undefined || page === undefined) return false;
      const words = inside(page, w.rect);
      return words !== "" && words !== inside(old, w.rect);
    });
  const written = (f: FieldModel): boolean => f.kind === "text" || f.kind === "combo";
  return fields.some((f) => written(f) && printed(f)) && fields.every((f) => !written(f) || answerOf(f) === "" || printed(f));
}
