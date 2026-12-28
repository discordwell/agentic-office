// kept_part_refers: a structural op is refused next to a kept part no holder shifts (a pivot table that lines would go
// through, a pivot's source that loses its headings or a column, slicers, timelines, a query table that fills no table, controls, OLE objects, external links, rich values, a VML
// part with controls), a column change next to a query table that fills a table, whose fields no holder rewrites,
// next to an opaque part on its sheet, or on a sheet whose worksheet part holds an element that can hold references
// and has no holder. "Next to" reads the part's reads and occupies: a line change moves cells of them, a rename or a
// delete of a sheet they lie on. Drawings, charts, notes and threaded comments are shifted by their holders, so they
// never refuse here, and a pivot's source takes a renamed sheet's name (pivots.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import { columnLetters, formatA1, type Area, type PartName } from "@agentic-office/types";
import type { KeptPart, SheetArea, SheetModel } from "../../sml/index.ts";
import { decodeAttribute, elementRange } from "../../xml/index.ts";
import { keptRefers, type KeptBlock } from "../refusals.ts";
import { childNamed, roundTokens } from "../sheet-xml.ts";
import { reaches } from "../span.ts";
import { namesSheet, tabName } from "./sheet-change.ts";
import { objectAreas } from "./objects.ts";
import { pivotStands } from "./pivots.ts";
import type { AnyChange, HolderBook, HolderChange, TabChange } from "../types.ts";

/** Elements of a worksheet that can hold references and that no holder rewrites. */
const UNHELD = [
  "scenarios",
  "dataConsolidate",
  "cellWatches",
  "oleObjects",
  "controls",
  "smartTags",
  "customSheetViews",
  "webPublishItems",
  // Excel wraps <controls> and <oleObjects> in mc:AlternateContent.
  "AlternateContent",
];

const sheetOf = (book: HolderBook, key: SheetModel["key"]): SheetModel | undefined =>
  book.model.sheets.find((s) => s.key === key);

function nameOf(book: HolderBook, a: SheetArea): string {
  return formatA1(a.range, sheetOf(book, a.sheet)?.name ?? null);
}

/** The first line past every area on the changed sheet, where an insert moves none of them. */
function freeLine(areas: readonly Area[], c: HolderChange): string | null {
  if (areas.length === 0) return null;
  const last = Math.max(...areas.map((a) => (c.axis === "row" ? a.bottom : a.right)));
  return c.axis === "row" ? String(last + 1) : columnLetters(last + 1);
}

/** The areas of a part the change reaches: a line change moves cells of them; a tab change takes their sheet. */
function touched(areas: readonly SheetArea[], c: AnyChange): SheetArea[] {
  return areas.filter((a) => a.sheet === c.sheet && ("kind" in c || reaches(a.range, c)));
}

/** A part no holder shifts reads or occupies cells the change reaches, or is opaque on its sheet. A rename reaches
 * only what names the sheet: what the part reads there, not where it sits. */
function partBlock(book: HolderBook, p: KeptPart, c: AnyChange): KeptBlock | null {
  const sits = "kind" in c && c.kind === "rename" ? [] : touched(p.occupies, c);
  const hit = [...touched(p.reads, c), ...sits];
  const opaque = p.scan === "opaque" && p.sheet === c.sheet;
  if (hit.length === 0 && !opaque) return null;
  return {
    part: p.part,
    kind: p.kind,
    description: p.description,
    reads: p.reads.map((a) => nameOf(book, a)),
    occupies: p.occupies.map((a) => nameOf(book, a)),
    free:
      opaque || "kind" in c
        ? null
        : freeLine(
            hit.map((a) => a.range),
            c,
          ),
  };
}

/** An element of a worksheet no holder rewrites: on the changed sheet, or, for a tab change, naming its sheet. */
function unheld(book: HolderBook, c: AnyChange): KeptBlock | null {
  for (const sheet of book.model.sheets) {
    if (sheet.part === null || sheet.kind !== "worksheet") continue;
    const own = sheet.key === c.sheet;
    if (!own && !("kind" in c)) continue;
    if (own && "kind" in c && c.kind === "delete_sheet") continue;
    const t = roundTokens(book.doc, sheet.part);
    for (const local of UNHELD) {
      const el = childNamed(t, t.root, local);
      if (el === undefined) continue;
      // A sheet's new name is one for its objects too, and reaches those alone that say it.
      if ("kind" in c && (!own || c.kind === "rename")) {
        const r = elementRange(t, el);
        const text = decodeAttribute(t.source.slice(r.from, r.to));
        // A macro's own name may hold that of its sheet.
        if (own ? !namesSheet(text, `${tabName(c)}!`) && !namesSheet(text, `${tabName(c)}'!`) : !namesSheet(text, tabName(c))) continue;
      }
      const areas = "kind" in c ? null : objectAreas(book, sheet, t, el);
      if (areas !== null && !("kind" in c) && !areas.some((a) => reaches(a, c))) continue;
      const part: PartName = sheet.part;
      return {
        part,
        kind: "other",
        description: `<${local}> on ${sheet.name}, which no reference holder rewrites`,
        reads: [],
        occupies: [],
        free: areas === null || "kind" in c ? null : freeLine(areas, c),
      };
    }
  }
  return null;
}

/** Whether a holder takes the part through the change: a pivot table and its source where they stay whole (pivots.ts). */
function held(p: KeptPart, c: AnyChange): boolean {
  if (p.scan !== "complete") return false;
  if (p.kind === "pivot_table" || p.kind === "pivot_cache") return "kind" in c ? c.kind === "rename" : pivotStands(p, c);
  return p.shifts === "yes" || (p.shifts === "rows" && !("kind" in c) && c.axis === "row");
}

/** The refusal of the change next to what no holder rewrites, or null. */
export function keptGuard(book: HolderBook, c: HolderChange | TabChange): RefusalReason | null {
  for (const p of book.model.kept) {
    if (held(p, c)) continue;
    const b = partBlock(book, p, c);
    if (b !== null) return keptRefers(c, b);
  }
  const b = unheld(book, c);
  return b === null ? null : keptRefers(c, b);
}
