// The tables of a PDF's pages, read as those of a workbook made from it are (ao/book-from-pdf/found.ts): those its tags
// name, then those found where they name none, each a unit with its cells among the pages' other units. One whose words
// run over its columns, or fall into none, has no cells and is written a row a paragraph.
import type { PdfModel, TextLine } from "../../core/pdf/read/index.ts";
import { entriesOf, untagged } from "../book-from-pdf/found.ts";
import type { FaceOf } from "../book-from-pdf/look.ts";
import { goneOn } from "../book-from-pdf/over.ts";
import type { RawTable } from "../book-from-pdf/raw.ts";
import type { TaggedTable } from "../book-from-pdf/tagged.ts";
import type { RawUnit } from "./read.ts";
import { ofTags, type OfTags } from "./tag-tables.ts";
import { mainFace } from "./text.ts";
import type { Face } from "./types.ts";

const look = (f: Face | null): string => (f === null ? "" : `${f.font}|${f.size}|${f.bold}|${f.color}`);

/** What the reader took for a table's and stands in none, a heading where its face is that of the page's other headings. */
function apartFrom(unit: RawUnit, heads: ReadonlySet<string>, face: FaceOf): RawUnit[] {
  const out: { k: "heading" | "text"; lines: TextLine[] }[] = [];
  for (const line of unit.lines) {
    const k = heads.has(look(mainFace([line], face))) ? "heading" : "text";
    const last = out.at(-1);
    if (last?.k === k) last.lines.push(line);
    else out.push({ k, lines: [line] });
  }
  return out.map((o) => ({ ...unit, ...o, kind: o.k === "heading" ? "heading" : unit.kind }));
}

/** Whether a table is one beyond doubt: the pages' own reader took some of it for one, rules part its columns, it has heading rows, or it goes on from one that is. Others are left as the text they are. */
function sure(t: RawTable, known: ReadonlySet<TextLine>, before: RawTable | undefined, model: PdfModel, face: FaceOf): boolean {
  return t.ruled || (t.head ?? 0) > 0 || [...t.lines].some((l) => known.has(l)) || (before?.last === t.page - 1 && goneOn(before, t, model.pages, face) !== null);
}

/** The units with their tables, and the heading rows left out that a table repeats on its later pages. */
export interface Tabled {
  readonly units: readonly RawUnit[];
  readonly repeated: OfTags["repeated"];
}

export function withTables(units: readonly RawUnit[], tags: readonly TaggedTable[], model: PdfModel, running: ReadonlySet<TextLine>, face: FaceOf): Tabled {
  const named = ofTags(tags, units, model, running);
  const taken = new Set([...named.used, ...named.found.flatMap((t) => t.lines)]);
  const { tables, unread } = untagged(units.filter((u) => u.tag === null), [], taken, model, running, face);
  const known = new Set(units.flatMap((u) => (u.k === "table" ? u.lines : [])));
  const own = tables.reduce<RawTable[]>((kept, t) => (sure(t, known, kept.at(-1), model, face) ? [...kept, t] : kept), []);
  const found = [
    ...named.found,
    ...own.map((t) => ({ page: t.page, lines: [...t.lines], table: t.across ? ("no cells" as const) : t })),
    ...unread.filter((u) => u.lines.some((l) => !known.has(l))).map(({ page, lines }) => ({ page, lines, table: "no cells" as const })),
  ];
  const heads = new Set(units.flatMap((u) => (u.k === "heading" ? [look(mainFace(u.lines, face))] : [])));
  const out = entriesOf(units, found, named.used).flatMap((e): RawUnit[] => {
    if (e.k === "table") return [{ k: "table", kind: "table", page: e.table.page, lines: e.table.lines, tag: null, table: e.table.table, apart: new Map() }];
    return e.unit.k === "text" && e.unit.kind === "table" ? apartFrom(e.unit, heads, face) : [e.unit];
  });
  return { units: out, repeated: named.repeated };
}
