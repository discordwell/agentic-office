// A made PDF's pages as a test reads them: each page's drawing operators, and its links. Test code only.
import { readFileSync } from "node:fs";
import { dictOf, openObjects, refOf, type ObjectDoc, type PdfValue } from "@agentic-office/service/core/pdf/objects";
import { pageTree, resolve } from "@agentic-office/service/core/pdf/read";

export interface SheetLink {
  readonly rect: readonly number[];
  /** The address it opens, or the page it goes to, from 1. */
  readonly opens: string | number | null;
}

export interface Sheet {
  readonly ops: string;
  readonly links: readonly SheetLink[];
}

const latin1 = new TextDecoder("latin1");
const items = (doc: ObjectDoc, v: PdfValue | null | undefined): readonly PdfValue[] => {
  const list = resolve(doc, v);
  return list?.t === "array" ? list.v : [];
};

export async function sheetsOf(file: string): Promise<Sheet[]> {
  const opened = await openObjects(new Uint8Array(readFileSync(file)));
  if (!opened.ok) throw new Error(opened.refusal.reason);
  const { doc } = opened;
  const pages = pageTree(doc);
  return pages.map((page) => {
    const content = refOf(page.dict.get("Contents") ?? null);
    const data = content === null ? null : doc.decoded(content);
    const links = items(doc, page.dict.get("Annots")).map((a): SheetLink => {
      const d = dictOf(resolve(doc, a));
      const rect = items(doc, d?.get("Rect")).map((v) => (v.t === "num" ? v.v : Number.NaN));
      const uri = resolve(doc, dictOf(resolve(doc, d?.get("A")))?.get("URI"));
      const to = items(doc, d?.get("Dest"))[0];
      const at = pages.findIndex((p) => p.ref === refOf(to ?? null)) + 1;
      return { rect, opens: uri?.t === "str" ? latin1.decode(uri.v) : at === 0 ? null : at };
    });
    return { ops: data instanceof Uint8Array ? latin1.decode(data) : "", links };
  });
}
