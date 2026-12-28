// Where a link or a bookmark leads. A destination is read to the page it opens, a named one through the file's /Dests or
// /Names /Dests.
import type { LinkTarget } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { dictOf, nameOf, refOf, type ObjectDoc, type PdfDict, type PdfValue } from "../objects/index.ts";
import { toDisplayPoint, type PageNode } from "./pages.ts";
import { at, catalogOf, nameAt, nameTree, resolve, textAt, textString } from "./values.ts";

/** A destination as an explicit array, or null when it names none. */
export function explicitDest(doc: ObjectDoc, value: PdfValue | null | undefined): PdfValue | null {
  let v = resolve(doc, value);
  for (let hops = 0; hops < 4 && v !== null; hops++) {
    if (v.t === "array") return v;
    if (v.t === "dict") v = resolve(doc, v.v.get("D"));
    else if (v.t === "name" || v.t === "str") v = named(doc, v.t === "name" ? v.v : textString(v.v));
    else return null;
  }
  return null;
}

/** Each name table, read once however many of a file's links go by it. */
const tables = new WeakMap<object, ReadonlyMap<string, PdfValue | null>>();
function tableOf(doc: ObjectDoc, root: PdfValue | null): ReadonlyMap<string, PdfValue | null> {
  const key = dictOf(root);
  const known = key === null ? undefined : tables.get(key);
  if (known !== undefined) return known;
  // Of two entries of one name the first counts.
  const table = new Map(nameTree(doc, root).toReversed().map((e) => [e.key, e.value] as const));
  if (key !== null) tables.set(key, table);
  return table;
}

function named(doc: ObjectDoc, name: string): PdfValue | null {
  const catalog = catalogOf(doc);
  const old = dictOf(at(doc, catalog, "Dests"))?.get(name);
  return resolve(doc, old ?? tableOf(doc, at(doc, at(doc, catalog, "Names"), "Dests")).get(name));
}

/** The destination of a link or a bookmark: its /Dest, or its GoTo action's; null when it opens no page here. */
export function destOf(doc: ObjectDoc, dict: ReadonlyMap<string, PdfValue>): PdfValue | null {
  const dest = dict.get("Dest");
  if (dest !== undefined) return explicitDest(doc, dest);
  const action = dictOf(resolve(doc, dict.get("A")));
  if (action === null || nameOf(resolve(doc, action.get("S"))) !== "GoTo") return null;
  return explicitDest(doc, action.get("D"));
}

/** The page reference an explicit destination opens. */
export const destPage = (dest: PdfValue | null): ObjRef | null =>
  dest?.t === "array" ? refOf(dest.v[0]) : null;

/** What an action does that opens no page of the file. */
const DOES: Readonly<Record<string, string>> = {
  JavaScript: "runs a script",
  Launch: "opens another file",
  GoToR: "opens another file",
  GoToE: "opens an attached file",
  SubmitForm: "sends the form's values",
  ResetForm: "empties the form",
  ImportData: "fills the form from a file",
  Hide: "shows or hides something",
  SetOCGState: "shows or hides something",
  Named: "moves through the pages",
};

/** Where the display top of the place an explicit destination names is on its page; null where it names the page alone. */
function topOf(doc: ObjectDoc, dest: PdfValue & { readonly t: "array" }, page: PageNode): number | null {
  const fit = resolve(doc, dest.v[1]);
  const view = fit?.t === "name" ? fit.v : null;
  const yAt = view === "XYZ" ? 3 : view === "FitH" || view === "FitBH" ? 2 : view === "FitR" ? 5 : -1;
  const y = yAt < 0 ? null : resolve(doc, dest.v[yAt]);
  return y?.t === "num" ? toDisplayPoint(page, 0, y.v).y : null;
}

/** Where a link's or a bookmark's dictionary leads; null where it leads nowhere. */
export function targetOf(doc: ObjectDoc, dict: PdfDict, pages: ReadonlyMap<ObjRef, PageNode>): LinkTarget | null {
  const dest = destOf(doc, dict);
  const page = pages.get(destPage(dest) ?? ("" as ObjRef));
  if (dest?.t === "array" && page !== undefined) return { page: page.key, top: topOf(doc, dest, page) };
  const action = resolve(doc, dict.get("A"));
  const does = nameAt(doc, action, "S");
  if (does === "URI") return { url: textAt(doc, action, "URI") ?? "" };
  if (does === null || does === "GoTo") return null;
  return { does: DOES[does] ?? "does something else" };
}
