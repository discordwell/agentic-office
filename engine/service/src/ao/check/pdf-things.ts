// What a PDF holds, as the check compares two of them: the fields of its form and what they answer, notes, links,
// bookmarks, attached files, signatures, pictures and the tags a screen reader goes by.
import type { FieldModel, OutlineItem } from "@agentic-office/contracts";
import { dictOf, type ObjectDoc } from "../../core/pdf/objects/index.ts";
import { destOf, destPage } from "../../core/pdf/pages/outline.ts";
import { annotsOf } from "../../core/pdf/pages/page.ts";
import { at, pageTree, resolve, textString, type PageModel, type PdfModel } from "../../core/pdf/read/index.ts";
import { paired, type Pairs } from "./pairs.ts";
import { type Holding, type Thing, type ThingKind } from "./things.ts";

export interface PdfRead {
  readonly doc: ObjectDoc;
  readonly model: PdfModel;
}

export const wordsOn = (p: PageModel): string => p.lines.map((l) => l.text).join(" ").replace(/\s+/gu, " ").trim();

/** Which page of the new file each of the old one is. */
export const pagesNow = (was: PdfModel, now: PdfModel): Pairs<PageModel> => paired(was.pages, now.pages, wordsOn);

export const pageName = (m: PdfModel, p: PageModel): string => `page ${m.pages.indexOf(p) + 1}`;

/** What a field answers, as a person reads it; "" for none. */
export function answerOf(f: FieldModel): string {
  if (f.value.v === "text") return f.value.text.trim();
  if (f.value.v === "chosen") return f.value.exports.join(", ");
  return f.value.v === "state" && f.value.on ? "ticked" : "";
}

/** A field by the words printed beside it, else by its name. */
export const fieldName = (f: FieldModel): string => f.label.text ?? f.tooltip ?? f.fullName;

type Found = Pick<Thing, "kind" | "same" | "words">;

function linksOn({ doc }: PdfRead): Map<string, Found[]> {
  return new Map(
    pageTree(doc).map((node) => [
      String(node.key),
      annotsOf(doc, node).flatMap((entry): Found[] => {
        const d = dictOf(resolve(doc, entry));
        if (d === null) return [];
        const uri = at(doc, at(doc, resolve(doc, entry), "A"), "URI");
        const words = uri?.t === "str" ? textString(uri.v) : "";
        return words !== "" || destPage(destOf(doc, d)) !== null ? [{ kind: "link", same: words, words }] : [];
      }),
    ]),
  );
}

const titles = (items: readonly OutlineItem[]): string[] => items.flatMap((i) => [i.title.trim(), ...titles(i.children)]);

/** `home`: what the old file calls the page, for the new file's holding. */
export function pdfHolding(read: PdfRead, home: (p: PageModel) => string): Holding {
  const { model } = read;
  const links = linksOn(read);
  const thing = (kind: ThingKind, on: string, same: string, words: string, beside: readonly string[] = []): Thing => ({ kind, home: on, same, words, place: "", beside });
  const homes = new Set(model.pages.map(home));
  const homeOf = new Map(model.pages.map((p) => [p.key, home(p)] as const));
  const fields = (model.form?.fields ?? []).filter((f) => f.kind !== "signature");
  const pagesOf = (f: FieldModel): string[] => f.widgets.flatMap((w) => homeOf.get(w.page) ?? []);
  return {
    things: [
      ...fields.map((f) => thing("form field", "the form", f.fullName, fieldName(f), pagesOf(f))),
      ...model.notes.filter((n) => !n.hidden && n.replyTo === null).map((n) => {
        const on = homeOf.get(n.page) ?? "the file";
        return thing("note", on, n.text ?? n.on?.quoted ?? "", n.text ?? n.on?.quoted ?? "", [on]);
      }),
      ...model.pages.flatMap((p) => {
        const on = home(p);
        return [
          ...(links.get(String(p.key)) ?? []).map((l) => thing(l.kind, on, l.same, l.words, [on])),
          ...p.images.map((i) => thing("picture", on, `${i.px.w} × ${i.px.h}`, "", [on])),
        ];
      }),
      ...titles(model.outline).map((t) => thing("bookmark", "the file", t, t)),
      ...model.attachments.map((a) => thing("attachment", "the file", a.name, a.name)),
      ...model.signatures.filter((s) => s.kind !== "usage_rights").map((s) => thing("signature", "the file", s.field ?? "", s.signer ?? "")),
      ...(model.tags === null ? [] : [thing("tags", "the file", "", "")]),
    ],
    stands: (beside) => homes.has(beside),
  };
}
