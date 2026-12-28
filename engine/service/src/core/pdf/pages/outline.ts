// Bookmarks as a page list carries them. A destination is written as an explicit one (read/destinations.ts), so the
// result needs no file's name table. A bookmark whose page was taken out goes and is named, its own bookmarks taking its place; the files'
// bookmarks follow one another in the order of each file's first page.
import type { ActingBookmark } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import {
  dictOf,
  nameOf,
  PDF_NULL,
  pdfArray,
  pdfDict,
  pdfName,
  pdfNum,
  pdfRef,
  pdfStr,
  refOf,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { textBytes } from "../fill/text-bytes.ts";
import { destOf, destPage } from "../read/destinations.ts";
import { at, catalogOf, resolve, textString } from "../read/index.ts";
import { nameAt } from "../read/values.ts";
import type { Copier, Numbers, Written } from "./copy.ts";

interface Item {
  readonly title: PdfValue;
  readonly dest: PdfValue | null;
  readonly action: PdfValue | null;
  readonly style: readonly (readonly [string, PdfValue])[];
  readonly open: boolean;
  readonly kids: readonly Item[];
}

/** A new bookmark to the top of a page, over the bookmarks of the file that it is of. */
export const titledItem = (title: string, page: ObjRef, kids: readonly Item[]): Item => ({
  title: pdfStr(textBytes(title)),
  dest: pdfArray([pdfRef(page), pdfName("XYZ"), PDF_NULL, PDF_NULL, PDF_NULL]),
  action: null,
  style: [],
  open: false,
  kids,
});

export interface Bookmarks {
  readonly items: readonly Item[];
  readonly kept: number;
  readonly dropped: readonly string[];
  /** Those kept that run a script or open a file, as they came. */
  readonly acting: readonly ActingBookmark[];
}

/** What a bookmark's action does where it opens no page of its file and no web page: null for one that does neither. */
function acting(doc: ObjectDoc, title: string, action: PdfValue | null): ActingBookmark | null {
  const a = resolve(doc, action);
  const does = nameAt(doc, a, "S");
  if (does === "JavaScript") return { title, file: null };
  if (does !== "Launch" && does !== "GoToR") return null;
  const file = at(doc, a, "F") ?? at(doc, at(doc, a, "Win"), "F");
  const name = file?.t === "str" ? file : (at(doc, file, "UF") ?? at(doc, file, "F"));
  return { title, file: name?.t === "str" ? textString(name.v) : "" };
}

/** A file's bookmarks whose page is kept, translated into the result. */
export function bookmarksOf(
  doc: ObjectDoc,
  pages: ReadonlyMap<ObjRef, ObjRef | null>,
  copy: Copier,
): Bookmarks {
  const dropped: string[] = [];
  const acts: ActingBookmark[] = [];
  let kept = 0;
  const seen = new Set<ObjRef>();
  const chain = (first: PdfValue | null | undefined, depth: number): Item[] => {
    const out: Item[] = [];
    let ref = refOf(first ?? null);
    while (ref !== null && !seen.has(ref) && depth < 32) {
      seen.add(ref);
      const d = dictOf(doc.get(ref));
      if (d === null) break;
      const kids = chain(d.get("First"), depth + 1);
      const title = resolve(doc, d.get("Title"));
      const text = title?.t === "str" ? textString(title.v) : "";
      const dest = destOf(doc, d);
      const page = destPage(dest);
      const action = d.has("Dest") || dest !== null ? null : (d.get("A") ?? null);
      if (page !== null && pages.has(page) && pages.get(page) === null) {
        dropped.push(text);
        out.push(...kids);
      } else {
        kept++;
        const act = acting(doc, text, action);
        if (act !== null) acts.push(act);
        const count = resolve(doc, d.get("Count"));
        out.push({
          title: copy.value(title ?? { t: "str", v: new Uint8Array() }),
          dest: dest === null || (page !== null && !pages.has(page)) ? null : copy.value(dest),
          action: action === null ? null : copy.value(action),
          style: (["C", "F"] as const).flatMap((k) => {
            const v = d.get(k);
            return v === undefined ? [] : [[k, copy.value(v)] as const];
          }),
          open: count?.t === "num" && count.v > 0,
          kids,
        });
      }
      ref = refOf(d.get("Next") ?? null);
    }
    return out;
  };
  const items = chain(dictOf(at(doc, catalogOf(doc), "Outlines"))?.get("First"), 0);
  return { items, kept, dropped, acting: acts };
}

/** Items a reader shows with these open: each one, and the shown items under the open ones. */
const shown = (items: readonly Item[]): number =>
  items.reduce((n, i) => n + 1 + (i.open ? shown(i.kids) : 0), 0);

/** The bookmarks written as new objects under one /Outlines; null when there are none. */
export function writeBookmarks(
  items: readonly Item[],
  numbers: Numbers,
  out: Map<number, Written>,
): ObjRef | null {
  if (items.length === 0) return null;
  const root = numbers.next();
  const put = (ref: ObjRef, value: PdfValue): void => {
    const [num = "0", gen = "0"] = ref.split(" ");
    out.set(Number(num), { num: Number(num), gen: Number(gen), value });
  };
  const level = (list: readonly Item[], parent: ObjRef): { first: ObjRef; last: ObjRef } => {
    const refs = list.map(() => numbers.next());
    list.forEach((item, i) => {
      const ref = refs[i] as ObjRef;
      const under = item.kids.length === 0 ? null : level(item.kids, ref);
      const count = item.open ? shown(item.kids) : -item.kids.length;
      const prev = refs[i - 1];
      const next = refs[i + 1];
      put(
        ref,
        pdfDict([
          ["Title", item.title],
          ["Parent", pdfRef(parent)],
          ...(prev === undefined ? [] : [["Prev", pdfRef(prev)] as const]),
          ...(next === undefined ? [] : [["Next", pdfRef(next)] as const]),
          ...(under === null
            ? []
            : ([
                ["First", pdfRef(under.first)],
                ["Last", pdfRef(under.last)],
                ["Count", pdfNum(count)],
              ] as const)),
          ...(item.dest === null ? [] : [["Dest", item.dest] as const]),
          ...(item.action === null ? [] : [["A", item.action] as const]),
          ...item.style,
        ]),
      );
    });
    return { first: refs[0] as ObjRef, last: refs.at(-1) as ObjRef };
  };
  const top = level(items, root);
  put(
    root,
    pdfDict([
      ["Type", pdfName("Outlines")],
      ["First", pdfRef(top.first)],
      ["Last", pdfRef(top.last)],
      ["Count", pdfNum(shown(items))],
    ]),
  );
  return root;
}
