// A worksheet's print header and footer (<headerFooter>, ECMA-376 Part 1 §18.3.1.46): a book whose sheets carry one
// alike, such as a classification marking, gives it to a sheet the tools add, as a person copying the sheet would
// keep it. One that draws a picture (&G) needs a drawing part of its own and is not given.
import type { OpenDocument } from "@agentic-office/contracts";
import { partXml } from "../opc/index.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { elementRange, type XmlTokens } from "../xml/index.ts";
import { childNamed } from "../refs/sheet-xml.ts";

/** A worksheet's <headerFooter> with its prefixes dropped; null where it has none that prints words. */
export function marksOf(doc: OpenDocument, sheet: SheetModel): string | null {
  if (sheet.kind !== "worksheet" || sheet.part === null) return null;
  const read = partXml(doc, sheet.part);
  if (read === undefined || !read.ok) return null;
  const t: XmlTokens = read.xml.tokens;
  const el = childNamed(t, t.root, "headerFooter");
  if (el === undefined) return null;
  const r = elementRange(t, el);
  const xml = t.source.slice(r.from, r.to).replace(/<(\/?)[\w.-]+:/gu, "<$1");
  return marksText(xml) === "" || xml.includes("&amp;G") ? null : xml;
}

/** The words a <headerFooter> prints, those at the left, in the middle and at the right parted, its codes for font, size and colour dropped. */
export function marksText(xml: string): string {
  const parts = [...xml.matchAll(/<(\w+)>([^<]*)<\/\1>/gu)].flatMap((m) =>
    (m[2] ?? "")
      .replaceAll("&quot;", '"')
      .replaceAll("&amp;", "&")
      .replace(/&"[^"]*"|&K[0-9A-Fa-f]{6}|&\d+|&[BIUSEXYOH]/gu, "")
      .replace(/_x000[ad]_/giu, " ")
      .split(/&[LCR]/u)
      .map((p) => p.replaceAll("&lt;", "<").replaceAll("&gt;", ">").trim()),
  );
  return [...new Set(parts.filter((p) => p !== ""))].join(" · ");
}

/** The header and footer every sheet of the book that carries one carries alike; null where none does, or they differ. */
export function bookMarks(doc: OpenDocument, model: WorkbookModel): string | null {
  const all = new Set(model.sheets.flatMap((s) => marksOf(doc, s) ?? []));
  return all.size === 1 ? ([...all][0] ?? null) : null;
}
