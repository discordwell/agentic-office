// The pivot sources holder: the sheet a pivot table's cache reads its rows from is named in an attribute, by itself or
// in a range's name, not in a formula, and takes a renamed sheet's new name, as the cached rows and the pivot table
// stay as they are. A source in another workbook has its own relationship and names no sheet here. A change that moves
// cells of a source, or deletes its sheet, is refused before (kept.ts).
import { attributesOf, type XmlTokens } from "../../xml/index.ts";
import { formulaUnparsed } from "../refusals.ts";
import { attrAt, attrSplice, tokensOf } from "../sheet-xml.ts";
import {
  EditsBuilder,
  type AnyChange,
  type HolderBook,
  type HolderResult,
  type ReferenceHolder,
  type SheetRename,
} from "../types.ts";
import { renamedPlace } from "./sheet-change.ts";
import { descendantsNamed } from "./xml.ts";

/** The attribute that names the renamed sheet, and its text after the rename, null for one that cannot be read. */
interface Renamed {
  readonly attr: "sheet" | "name";
  readonly now: string | null;
}

/** What the rename makes of a source; null when it reads another sheet, or a range of another workbook. */
function renamedSource(t: XmlTokens, el: number, c: SheetRename): Renamed | null {
  if (attributesOf(t, el).some((a) => a.name.endsWith(":id"))) return null;
  const sheet = attrAt(t, el, "sheet");
  if (sheet?.value.toLowerCase() === c.from.toLowerCase()) return { attr: "sheet", now: c.to };
  const name = attrAt(t, el, "name");
  if (name === null) return null;
  const now = renamedPlace(name.value, c);
  return now === name.value ? null : { attr: "name", now };
}

function rewrite(book: HolderBook, c: AnyChange): HolderResult {
  const out = new EditsBuilder();
  if (!("kind" in c) || c.kind !== "rename") return out.done();
  for (const k of book.model.kept) {
    if (k.kind !== "pivot_cache" || !k.reads.some((a) => a.sheet === c.sheet)) continue;
    const t = tokensOf(book.doc, k.part);
    const sources = ["worksheetSource", "rangeSet"].flatMap((local) => descendantsNamed(t, local));
    for (const el of sources) {
      const r = renamedSource(t, el, c);
      if (r === null) continue;
      if (r.now === null) return { refused: formulaUnparsed(c, [`the source of ${k.part}`]) };
      out.splice(k.part, attrSplice(t, el, r.attr, r.now));
      out.rewrites.push({ at: k.part, holder: "pivot_sources", now: r.now, where: null });
    }
  }
  return out.done();
}

export const pivotSourcesHolder: ReferenceHolder = { kind: "pivot_sources", ops: ["rename"], rewrite };
