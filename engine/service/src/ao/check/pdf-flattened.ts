// A form flattened on purpose, or some of its fields: the answers, the ticks and the empty boxes stand printed on the
// page. Nothing a person would miss is gone then. Fields that went with their answers are, and so is a form of which a
// program left the boxes.
import type { FieldModel } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { dictOf, nameOf } from "../../core/pdf/objects/index.ts";
import { annotsOf } from "../../core/pdf/pages/page.ts";
import { at, pageTree, resolve, type PageModel } from "../../core/pdf/read/index.ts";
import { formXObjects, type PageNode } from "../../core/pdf/read/pages.ts";
import { under } from "../../core/pdf/read/links.ts";
import { lookOf } from "./pdf-looks.ts";
import { answerOf, fieldName, type PdfRead } from "./pdf-things.ts";
import { cut, some, type Finding } from "./things.ts";

const inside = (p: PageModel, box: Rect): string => p.lines.map((l) => under(l, box)).join("").replace(/\s+/gu, "");

/** Whether a field's box is still on a page, listed in a form or not. */
const boxLeft = ({ doc }: PdfRead): boolean =>
  pageTree(doc).some((page) => annotsOf(doc, page).some((a) => dictOf(resolve(doc, a)) !== null && nameOf(at(doc, resolve(doc, a), "Subtype")) === "Widget"));

/** `to`: as for `flattened`. The fields whose boxes the pages still have where the file has no form any more, as two calls that write pages anew leave it. */
export function unlisted(was: PdfRead, now: PdfRead, to: ReadonlyMap<PageModel, PageModel>): Finding[] {
  const stand = new Set(was.model.pages.filter((p) => to.has(p)).map((p) => p.key));
  const fields = (was.model.form?.fields ?? []).filter((f) => f.kind !== "signature" && f.widgets.some((w) => stand.has(w.page)));
  if (fields.length === 0 || (now.model.form?.fields ?? []).length > 0 || !boxLeft(now)) return [];
  const names = some(fields.map((f) => `"${cut(fieldName(f), 32)}"`));
  const [one, are] = fields.length === 1 ? [`the form field ${names}`, "is"] : [`${fields.length} form fields (${names})`, "are"];
  return [
    {
      key: "form unlisted",
      at: "the form",
      seen: `${one} ${are} gone from it: the pages still have their boxes, but the file lists no form any more (/AcroForm), so many programs let nobody fill them in`,
      fix: "Make the change again on a copy of the file as it was, with calls that keep the form (PyMuPDF: `doc.delete_page(n)` and `doc.move_page(n, to)`, not `doc.select`; pypdf: `w = PdfWriter(clone_from=old_name)` and `w.remove_page(n)`, not `w.add_page`)",
      rank: 1,
    },
  ];
}

const keyOf = (d: Uint8Array): string => Buffer.from(d).toString("latin1");

/** `to`: the page of the new file each of the old one is. By its name, whether a field that is gone stands printed on the page, or went with a form whose answers all do. */
export function flattened(was: PdfRead, now: PdfRead, to: ReadonlyMap<PageModel, PageModel>): (name: string) => boolean {
  const left = new Set((now.model.form?.fields ?? []).map((f) => f.fullName));
  const fields = (was.model.form?.fields ?? []).filter((f) => f.kind !== "signature" && !left.has(f.fullName));
  if (fields.length === 0) return () => false;
  const pages = new Map(was.model.pages.map((p) => [p.key, p] as const));
  /** What a page draws as pieces of their own: a program that flattens a form leaves the look of each field so, a tick or an empty box too. */
  const pieces = (n: PageNode): Set<string> =>
    new Set([...formXObjects(now.doc, n.resources)].map((ref) => now.doc.decoded(ref)).flatMap((d) => (d instanceof Uint8Array ? [keyOf(d)] : [])));
  const drawn = new Map(pageTree(now.doc).map((n) => [n.key, pieces(n)] as const));
  /** Whether words stand in one of a field's boxes that the page itself did not print there, or its look is drawn on the page. */
  const printed = (f: FieldModel): boolean =>
    f.widgets.some((w) => {
      const old = pages.get(w.page);
      const page = old === undefined ? undefined : to.get(old);
      if (old === undefined || page === undefined) return false;
      const look = lookOf(was.doc, w.ref);
      return !["", inside(old, w.rect)].includes(inside(page, w.rect)) || (look !== null && drawn.get(page.key)?.has(keyOf(look.data)) === true);
    });
  const written = (f: FieldModel): boolean => f.kind === "text" || f.kind === "combo";
  const own = new Set(fields.filter(printed));
  const isWhole = left.size === 0 && !boxLeft(now) && fields.some((f) => written(f) && own.has(f)) && fields.every((f) => !written(f) || answerOf(f) === "" || own.has(f));
  const stand = new Set((isWhole ? fields : [...own]).map((f) => f.fullName));
  return (name) => stand.has(name);
}
