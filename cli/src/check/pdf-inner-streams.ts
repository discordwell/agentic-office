// What a PDF shows is held in streams, each of which has to be an object of its own that others point to. pypdf writes
// one that a script set right into a page or a note where the script put it, and viewers cannot read the object that
// holds it: PDFium and MuPDF show such a page blank, MuPDF leaves out a box with such a look and PDFium draws one of
// its own (measured). What else a check finds in the file hangs on that, so it is said alone.
import type { ObjRef } from "@agentic-office/types";
import { cut, fieldName, some, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import { bytesOf, dictOf, type ObjectDoc, type PdfValue } from "@agentic-office/service/core/pdf/objects";
import { at, pageTree, textString } from "@agentic-office/service/core/pdf/read";
import { written } from "@agentic-office/service/ao/found";

/** The way to a stream written inside a value, by the names it stands under; null where there is none. */
function innerStream(value: PdfValue | null | undefined): readonly string[] | null {
  const under = value?.t === "dict" ? [...value.v] : value?.t === "array" ? value.v.map((v): [string, PdfValue] => ["", v]) : [];
  for (const [key, v] of under) {
    const way = v.t === "stream" ? [] : innerStream(v);
    if (way !== null) return [written(key), ...way].filter((k) => k !== "");
  }
  return null;
}

/** The same of an object, and of the lists under `keys` that it points to. */
function innerOf(doc: ObjectDoc, ref: ObjRef, ...keys: readonly string[]): readonly string[] | null {
  const own = doc.get(ref);
  const way = innerStream(own);
  if (way !== null) return way;
  let list: PdfValue | null = own;
  for (const [i, key] of keys.entries()) {
    list = at(doc, list, key);
    const inner = list?.t === "stream" ? null : innerStream(list);
    if (inner !== null) return [...keys.slice(0, i + 1), ...inner];
  }
  return null;
}

/** An object that viewers cannot read, as its page or its own words name it, with what in it holds the stream. */
interface Unread {
  readonly name: string;
  readonly page: number | null;
  readonly way: readonly string[];
}

function unreadIn({ doc, model }: PdfRead): Unread[] {
  const fields = new Map((model.form?.fields ?? []).flatMap((f) => f.widgets.map((w) => [w.ref, fieldName(f)] as const)));
  const wordsOf = (ref: ObjRef): string => {
    const own = bytesOf(at(doc, { t: "ref", v: ref }, "Contents"));
    return fields.get(ref) ?? (own === null ? "" : textString(own));
  };
  return pageTree(doc).flatMap(({ ref, dict }, i): Unread[] => {
    const page = innerOf(doc, ref, "Resources", "XObject");
    const annots = at(doc, { t: "dict", v: dict }, "Annots");
    const boxes = (annots?.t === "array" ? annots.v : []).flatMap((a): Unread[] => {
      const way = a.t === "ref" ? innerOf(doc, a.v, "AP", "N") : null;
      return a.t !== "ref" || way === null ? [] : [{ name: `"${cut(wordsOf(a.v), 32)}"`, page: null, way }];
    });
    return [...(page === null ? [] : [{ name: `page ${i + 1}`, page: i + 1, way: page }]), ...boxes];
  });
}

/** A way as a script goes it, from the object at hand. */
const scripted = (way: readonly string[]): string =>
  way.map((k, i) => (i < way.length - 1 ? `["/${k}"]` : `[NameObject("/${k}")]`)).join("");

export function innerStreams(was: PdfRead | null, now: PdfRead): Finding[] {
  const had = new Set((was === null ? [] : unreadIn(was)).map((u) => u.name));
  const found = unreadIn(now).filter((u) => !had.has(u.name));
  const pages = found.filter((u) => u.page !== null);
  const boxes = found.filter((u) => u.page === null);
  const line = (of: readonly Unread[], thing: "page" | "box", shown: string): Finding[] => {
    const [first] = of;
    if (first === undefined) return [];
    const names = [...new Set(of.map((u) => u.name))];
    return [
      {
        key: `inner streams ${names.join("|")}`,
        at: "the file",
        seen: `${some(names)} ${of.length === 1 ? "holds" : "hold"} a drawing written inside the ${thing}'s own object (/${first.way.join(" /")}), where a PDF needs it as an object of its own: ${shown}`,
        fix: `Add the drawing to the file and point to it there (pypdf: ${thing === "page" ? "page" : "annot"}${scripted(first.way)} = writer._add_object(drawing)), then check the file again: what else is wrong in it shows only then`,
        rank: 1,
      },
    ];
  };
  return [
    ...line(pages, "page", `some viewers, Chrome among them, show ${pages.length === 1 ? "that page" : "those pages"} blank`),
    ...line(boxes, "box", `some viewers leave ${boxes.length === 1 ? "that box" : "those boxes"} out`),
  ];
}
