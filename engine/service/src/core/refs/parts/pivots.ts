// The pivot sources holder: the sheet and the range a pivot table's cache reads its rows from are named in attributes,
// not in a formula. The sheet takes a renamed sheet's new name, and the range moves, grows and shrinks with the rows of
// its list as a formula's does; a source that is a table or a name goes with that. A pivot table itself stands where
// lines put in or taken out before it leave it. What it shows stays what it was until Excel refreshes it, which the
// file asks for where its rows changed (pivotsAsked). A source in another workbook has its own relationship and names no
// sheet here. A change that takes a source's headings, or all its rows, a column of it or a part of the pivot table
// itself, or deletes its sheet, is refused before (kept.ts).
import { formatA1, parseA1, type Area, type CellAt, type PartName, type SheetKey } from "@agentic-office/types";
import { relationshipsOf, replaceParts, type PartEdit } from "../../opc/index.ts";
import { readWorkbook, type KeptPart } from "../../sml/index.ts";
import { attributesOf, spliceXml, type XmlTokens } from "../../xml/index.ts";
import { formulaUnparsed } from "../refusals.ts";
import { attrAt, attrSplice, tokensOf } from "../sheet-xml.ts";
import { deletedSpan, sameArea, shiftArea, shiftSpan, spanOf } from "../span.ts";
import {
  EditsBuilder,
  type AnyChange,
  type HolderBook,
  type HolderChange,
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

/** The ranges in attributes that a line change moves: the sources on its sheet, and where the pivot tables of it stand. */
function shifted(book: HolderBook, c: HolderChange, out: EditsBuilder): void {
  const move = (part: PartName, t: XmlTokens, el: number, by: HolderChange): void => {
    const ref = attrAt(t, el, "ref");
    const p = ref === null ? null : parseA1(ref.value);
    if (ref === null || p?.ok !== true) return;
    const { top, left, bottom, right } = p.range;
    const now = shiftArea({ top, left, bottom, right }, by);
    if (now === null || sameArea(now, p.range)) return;
    out.splice(part, attrSplice(t, el, "ref", formatA1(now, null)));
    out.rewrites.push({ at: part, holder: "pivot_sources", now: formatA1(now, null), where: null });
  };
  const name = book.model.sheets.find((s) => s.key === c.sheet)?.name.toLowerCase();
  for (const k of book.model.kept) {
    const t = k.kind === "pivot_cache" && k.reads.some((a) => a.sheet === c.sheet) ? tokensOf(book.doc, k.part) : null;
    if (t !== null)
      for (const el of ["worksheetSource", "rangeSet"].flatMap((local) => descendantsNamed(t, local)))
        if (attrAt(t, el, "sheet")?.value.toLowerCase() === name && !attributesOf(t, el).some((a) => a.name.endsWith(":id"))) move(k.part, t, el, c);
    if (k.kind !== "pivot_table" || !k.occupies.some((a) => a.sheet === c.sheet)) continue;
    const own = tokensOf(book.doc, k.part);
    // Where it stands grows with no list: a refresh draws it anew.
    for (const el of descendantsNamed(own, "location")) move(k.part, own, el, { ...c, grow: null });
  }
}

/** Whether a line change leaves a pivot table whole, and the headings and a row of what it counts. */
export function pivotStands(k: KeptPart, c: HolderChange): boolean {
  const [first, last] = c.delta > 0 ? [c.at, c.at] : deletedSpan(c);
  const own = k.occupies.filter((a) => a.sheet === c.sheet).map((a) => spanOf(a.range, c));
  const [lo, hi] = [Math.min(...own.map(([a]) => a)), Math.max(...own.map(([, b]) => b))];
  // Its filters stand over it, and move with it or not at all.
  if (own.length > 0 && !(c.delta > 0 ? c.at <= lo || c.at > hi : last < lo || first > hi)) return false;
  return k.reads
    .filter((a) => a.sheet === c.sheet)
    .every(({ range }) => {
      const [a, b] = spanOf(range, c);
      if (c.axis === "col") return c.delta > 0 ? c.at <= a || c.at > b : last < a || first > b;
      if (c.delta > 0) return true;
      const now = shiftSpan(a, b, c);
      return !(first <= a && last >= a) && now !== null && now[1] > now[0];
    });
}

export interface PivotsAsked {
  readonly book: HolderBook;
  readonly parts: readonly PartName[];
  /** The pivot tables that show what their lists held before, "Fees on Sums", with the cells they count. */
  readonly older: readonly { readonly name: string; readonly sheet: string; readonly counts: string }[];
}

/**
 * The book with each pivot table's cache asking Excel to bring it up to date as it opens the file, where what it counts
 * is not what it counted: one of `changed` is a cell of it, or it has other rows than in `was`.
 */
export function pivotsAsked(was: HolderBook, now: HolderBook, changed: readonly CellAt[]): PivotsAsked | string {
  const caches = now.model.kept.filter((k) => k.kind === "pivot_cache" && k.reads.length > 0);
  const size = (a: Area): string => `${a.bottom - a.top}:${a.right - a.left}`;
  const sizes = new Map(was.model.kept.map((k) => [k.part.toLowerCase(), k.reads.map((r) => size(r.range)).join()]));
  const stale = caches.filter(
    (k) =>
      sizes.get(k.part.toLowerCase()) !== k.reads.map((r) => size(r.range)).join() ||
      changed.some((at) => k.reads.some((r) => r.sheet === at.sheet && at.row >= r.range.top && at.row <= r.range.bottom && at.col >= r.range.left && at.col <= r.range.right)),
  );
  const edits = stale.flatMap((k): PartEdit[] => {
    const t = tokensOf(now.doc, k.part);
    const has = attrAt(t, t.root, "refreshOnLoad")?.value;
    return has === "1" || has === "true" ? [] : [{ part: k.part, text: spliceXml(t.source, [attrSplice(t, t.root, "refreshOnLoad", "1")]) }];
  });
  const written = edits.length === 0 ? null : replaceParts(now.doc, edits);
  if (written?.ok === false) return `pivot caches: ${written.refusal.detail}`;
  const read = written === null ? null : readWorkbook(written.doc);
  if (read?.ok === false) return `reread: ${read.refusal.detail}`;
  const book = written === null || read === null ? now : { doc: written.doc, model: read.model };
  const parts = new Set(stale.map((k) => k.part.toLowerCase()));
  const older = now.model.kept.flatMap((k) => {
    const [at, counts] = [k.occupies[0], k.reads[0]];
    const cache = k.kind === "pivot_table" ? relationshipsOf(now.doc, k.part).find((r) => r.type.endsWith("/pivotCacheDefinition"))?.part : null;
    if (cache == null || !parts.has(cache.toLowerCase()) || at === undefined || counts === undefined) return [];
    const own = tokensOf(now.doc, k.part);
    const sheet = (key: SheetKey): string => now.model.sheets.find((s) => s.key === key)?.name ?? "";
    return [{ name: attrAt(own, own.root, "name")?.value ?? "", sheet: sheet(at.sheet), counts: formatA1(counts.range, sheet(counts.sheet)) }];
  });
  return { book, parts: edits.map((e) => e.part), older };
}

function rewrite(book: HolderBook, c: AnyChange): HolderResult {
  const out = new EditsBuilder();
  if (!("kind" in c)) {
    shifted(book, c, out);
    return out.done();
  }
  if (c.kind !== "rename") return out.done();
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

export const pivotSourcesHolder: ReferenceHolder = { kind: "pivot_sources", ops: ["rename", "shift"], rewrite };
