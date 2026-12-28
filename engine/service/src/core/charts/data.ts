// Where a chart's data lives (ECMA-376 Part 1): its own workbook embedded in the file, a workbook outside it, or
// nowhere but the part's caches. An embedded workbook opens through the workbook core's own package and reader, so
// the cells a chart's references name read as the workbook tools read them.
import type { OpenDocument } from "@agentic-office/contracts";
import { formatA1, parseA1, type Area, type PartName } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage, packagePart, partBytes, relationshipsOf, type PackagePart } from "../opc/index.ts";
import {
  generalText,
  readWorkbook,
  renderNumber,
  type CellModel,
  type SheetModel,
  type WorkbookModel,
} from "../sml/index.ts";
import type { ChartPoints, ChartRead } from "./model.ts";

export type ChartSource =
  | { readonly kind: "embedded"; readonly part: PartName }
  | { readonly kind: "linked"; readonly target: string }
  | { readonly kind: "none" };

/** The relationship c:externalData names: a package part is the chart's own workbook; anything else is outside. */
export function chartSource(doc: OpenDocument, chart: PartName, read: ChartRead): ChartSource {
  if (read.data === null) return { kind: "none" };
  const rel = relationshipsOf(doc, chart).find((r) => r.id === read.data);
  if (rel === undefined) return { kind: "none" };
  if (rel.external || rel.part === null) return { kind: "linked", target: rel.target };
  if (!rel.type.endsWith("/package")) return { kind: "linked", target: rel.target };
  const bytes = partBytes(doc, rel.part);
  return bytes?.ok === true && bytes.bytes.length > 0
    ? { kind: "embedded", part: rel.part }
    : { kind: "none" };
}

export interface EmbeddedBook {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}

/** By the part that holds it, which a deck shares with the one it was made of for as long as no edit touches it. */
const opened = new WeakMap<PackagePart, EmbeddedBook | string>();

/** The embedded workbook, opened once; a string says why it does not open. */
export function openEmbedded(doc: OpenDocument, part: PartName): EmbeddedBook | string {
  const own = packagePart(doc, part);
  const hit = own === undefined ? undefined : opened.get(own);
  if (hit !== undefined) return hit;
  const bytes = partBytes(doc, part);
  let out: EmbeddedBook | string;
  if (bytes?.ok !== true) out = "its bytes do not read";
  else {
    const pkg = openPackage(bytes.bytes, DEFAULT_LIMITS, ["spreadsheet"]);
    const read = pkg.ok ? readWorkbook(pkg.doc) : null;
    out = !pkg.ok
      ? `it does not open as a workbook (${pkg.refusal.reason})`
      : read?.ok === true
        ? { doc: pkg.doc, model: read.model }
        : `its workbook does not read (${read?.ok === false ? read.refusal.reason : "unknown"})`;
  }
  if (own !== undefined) opened.set(own, out);
  return out;
}

export interface RefCells {
  readonly sheet: SheetModel;
  readonly area: Area;
  /** Row by row, left to right: a column range runs down, a row range across. */
  readonly cells: readonly { readonly row: number; readonly col: number }[];
}

/** The cells a chart reference names, "Sheet1!$B$2:$B$5"; null when it names no sheet of the book. */
export function refCells(book: WorkbookModel, ref: string): RefCells | null {
  const p = parseA1(ref);
  if (!p.ok || p.sheet === null) return null;
  const sheet = book.sheets.find((s) => s.name.toLowerCase() === p.sheet?.toLowerCase());
  if (sheet === undefined) return null;
  const a = p.range;
  const cells: { row: number; col: number }[] = [];
  for (let row = a.top; row <= a.bottom; row++)
    for (let col = a.left; col <= a.right; col++) cells.push({ row, col });
  return { sheet, area: a, cells };
}

/** The same for a reference that may be a name of the workbook, "[0]!boats", which stands for a block of cells or a table's column; null for one that is worked out. */
export function cellsRead(book: WorkbookModel, ref: string): RefCells | null {
  const own = refCells(book, ref);
  const name = own !== null ? undefined : /^(?:\[0\]|'[^'[\]]*'|[^'!()[\]]+)!([^!()]+)$/u.exec(ref)?.[1]?.toLowerCase();
  const said = name === undefined ? undefined : book.names.find((n) => n.name.toLowerCase() === name)?.formula.replace(/^=/u, "");
  if (said === undefined) return own;
  const [, table, column] = /^([^'!()[\]]+)\[([^'()[\]#@]+)\]$/u.exec(said) ?? [];
  for (const sheet of table === undefined ? [] : book.sheets)
    for (const t of sheet.tables) {
      const { top, bottom, left, right } = t.range;
      if (t.name.toLowerCase() !== table?.toLowerCase() || !t.header) continue;
      for (let col = left; col <= right; col++)
        if (String(cellPoint(sheet.cells.get(top, col)) ?? "").toLowerCase() === column?.toLowerCase())
          return refCells(book, formatA1({ top: top + 1, bottom: bottom - (t.totals ? 1 : 0), left: col, right: col }, sheet.name));
    }
  return refCells(book, said);
}

/** A cell as a chart caches it: a number, a text, or null for an empty cell. */
export function cellPoint(cell: CellModel | undefined): string | number | null {
  const v = cell?.cached ?? null;
  if (v === null) {
    const i = cell?.input;
    if (i?.kind === "number") return i.n;
    if (i?.kind === "text") return i.s;
    return null;
  }
  switch (v.kind) {
    case "number":
      return v.n;
    case "text":
      return v.s;
    case "bool":
      return v.b ? "TRUE" : "FALSE";
    case "error":
      return v.e;
  }
}

/** The cells of the workbook that hold a formula among those a chart is read from, as "Sheet1!B3". */
export function formulasRead(doc: OpenDocument, part: PartName, read: ChartRead): string[] {
  const src = chartSource(doc, part, read);
  const book = src.kind === "embedded" ? openEmbedded(doc, src.part) : "none";
  if (typeof book === "string") return [];
  const refs = read.series.flatMap((s) => [s.name?.ref ?? null, s.categories.ref, s.values.ref]);
  const cells = [...new Set(refs)].flatMap((ref) => {
    const r = ref === null ? null : refCells(book.model, ref);
    return (r?.cells ?? []).filter((c) => r?.sheet.cells.get(c.row, c.col)?.formula != null).map((c) => formatA1({ top: c.row, left: c.col, bottom: c.row, right: c.col }, r?.sheet.name ?? null));
  });
  return [...new Set(cells)];
}

const same = (a: string | number | null, b: string | number | null): boolean => {
  if (typeof a === "number" && typeof b === "number")
    return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
  if (typeof a === "number" && typeof b === "string") return generalText(a) === b;
  if (typeof a === "string" && typeof b === "number") return a === generalText(b);
  return (a ?? "") === (b ?? "");
};

export interface CacheDifference {
  /** From 0, in the chart's series order. */
  readonly series: number;
  readonly what: "name" | "category" | "value" | "count";
  /** From 0; null for a name or a count. */
  readonly point: number | null;
  readonly shown: string | number | null;
  readonly holds: string | number | null;
}

function pointDiffs(
  book: WorkbookModel,
  series: number,
  what: "category" | "value",
  p: ChartPoints,
): CacheDifference[] {
  if (p.ref === null || p.literal || p.kind === "multi") return [];
  const r = refCells(book, p.ref);
  if (r === null) return [];
  const out: CacheDifference[] = [];
  if (r.cells.length !== p.count)
    out.push({ series, what: "count", point: null, shown: p.count, holds: r.cells.length });
  for (const [i, c] of r.cells.entries()) {
    if (i >= p.count) break;
    const cell = r.sheet.cells.get(c.row, c.col);
    const holds = cellPoint(cell);
    const shown = p.points[i] ?? null;
    if (!same(shown, holds) && !shownAs(book, cell, holds, shown))
      out.push({ series, what, point: i, shown, holds });
  }
  return out;
}

/** A text cache's point that holds the text a number cell shows under its format: a date as its date. */
function shownAs(
  book: WorkbookModel,
  cell: CellModel | undefined,
  holds: string | number | null,
  shown: string | number | null,
): boolean {
  if (typeof holds !== "number" || typeof shown !== "string" || cell === undefined) return false;
  return textShown(book, cell) === shown;
}

/** What a cell shows: its words, or its number under its format; null for an empty one or one whose format draws nothing known. */
function textShown(book: WorkbookModel, cell: CellModel | undefined): string | null {
  const holds = cellPoint(cell);
  if (typeof holds !== "number" || cell === undefined) return typeof holds === "string" ? holds : null;
  const r = renderNumber({ kind: "number", n: holds }, book.styles.xf(cell.xf)?.code ?? "General", book.date1904);
  return "shown" in r ? r.shown : null;
}

/** What the cell of a chart's `i`th point shows, for a point that is read from cells. */
export function pointShown(book: WorkbookModel, p: ChartPoints, i: number): string | null {
  const r = p.ref === null || p.literal || p.kind === "multi" ? null : refCells(book, p.ref);
  const at = r?.cells[i];
  return r === null || at === undefined ? null : textShown(book, r.sheet.cells.get(at.row, at.col));
}

/** Each place the chart's caches differ from the cells they were read from. */
export function cacheDifferences(read: ChartRead, book: WorkbookModel): CacheDifference[] {
  return read.series.flatMap((s, i) => {
    const out: CacheDifference[] = [];
    const ref = s.name?.from === "cell" ? s.name.ref : null;
    const named = ref === null ? null : refCells(book, ref);
    const first = named?.cells[0];
    if (named != null && first !== undefined) {
      const holds = cellPoint(named.sheet.cells.get(first.row, first.col));
      if (!same(s.name?.text ?? "", holds))
        out.push({ series: i, what: "name", point: null, shown: s.name?.text ?? "", holds });
    }
    if (i === 0 || read.series[0]?.categories.ref !== s.categories.ref)
      for (const x of pointDiffs(book, i, "category", s.categories)) out.push(x);
    for (const x of pointDiffs(book, i, "value", s.values)) out.push(x);
    return out;
  });
}
