// The tables holder: each table part's ref and its autoFilter's, with the filter's column ids and sort ranges as the
// sheet's autofilter moves them, and its columns (table-columns.ts). A row inserted inside a table grows it; one
// inserted right after the last data row of a table with no totals row joins it under rule 6, which phases.ts signals
// through the change's grow, and phase 5 fills its calculated columns from their groups. A delete that takes a table's
// totals row leaves it a table without one, as Excel does, and a formula over that row, Table[#Totals], is a broken
// reference; so is a delete of its header row or every data row: Excel's treatment of a table left so is not modeled
// (inferred). calculatedColumnFormula, written for its column's first data row, and totalsRowFormula, for its
// totals cell, move by the anchored rule; a sheet rename or delete reaches them as it reaches cell formulas. A row
// inserted at the first data row lands inside the table, so the calculated formula is then read from the new first
// data row, as phase 5 fills it. A table on a deleted sheet goes with it. The defined name of the query table that
// fills a table takes the table's new range in names.ts.
import type { RefusalReason } from "@agentic-office/contracts";
import { quoteSheet, type Area } from "@agentic-office/types";
import type { SheetModel, TableModel } from "../../sml/index.ts";
import type { XmlSplice, XmlTokens } from "../../xml/index.ts";
import { translateFormula } from "../../formula/index.ts";
import { shiftRuleFormula, siteOf, type FormulaShift } from "../formulas.ts";
import { formulaUnparsed, threeD, wouldBreak } from "../refusals.ts";
import { filterColumns, sortState, type Pass } from "../sheet-ranges.ts";
import {
  areaOfText,
  areaText,
  attrAt,
  attrRemoval,
  attrSplice,
  childNamed,
  childrenNamed,
  removal,
  textOf,
  textSplice,
  tokensOf,
} from "../sheet-xml.ts";
import { deletedSpan, growsIn, inPlace, sameArea, shiftArea, shiftLine } from "../span.ts";
import {
  EditsBuilder,
  type AnyChange,
  type HolderBook,
  type HolderChange,
  type HolderResult,
  type ReferenceHolder,
} from "../types.ts";
import { headingSplices } from "./headings.ts";
import { changedName, namesSheet, readsUnnamed, tableSheets, tabFormula } from "./sheet-change.ts";
import { columnSplices, structuredReaders, totalsReaders } from "./table-columns.ts";

interface TablePass {
  readonly book: HolderBook;
  readonly sheet: SheetModel;
  readonly table: TableModel;
  readonly t: XmlTokens;
  readonly out: EditsBuilder;
}

/** `untotalled`: the change took its totals row. */
type Moved = { readonly range: Area; readonly untotalled?: true } | { readonly broken: string };

const dataOf = (x: TableModel): { first: number; last: number } => ({
  first: x.range.top + (x.header ? 1 : 0),
  last: x.range.bottom - (x.totals ? 1 : 0),
});

/** Rows inserted right under the table, or those there already that join it. */
const underIt = (x: TableModel, c: HolderChange): boolean =>
  growsIn(x.range.left, x.range.right, c) && (c.at === x.range.bottom + 1 || inPlace(c));

function rowsMoved(x: TableModel, c: HolderChange): Moved {
  const r = x.range;
  if (c.moves?.(r.left, r.right) === false) return { range: r };
  const data = dataOf(x);
  if (c.delta > 0) {
    if (c.at <= r.top) return { range: { ...r, top: r.top + c.delta, bottom: r.bottom + c.delta } };
    if (c.at <= r.bottom) return { range: { ...r, bottom: r.bottom + c.delta } };
    const g = c.grow;
    const grows =
      !x.totals &&
      underIt(x, c) &&
      g !== null &&
      g.first === data.first &&
      g.last === data.last;
    return { range: grows ? { ...r, bottom: r.bottom + c.delta } : r };
  }
  const [d0, d1] = deletedSpan(c);
  const hit = (n: number): boolean => n >= d0 && n <= d1;
  if (x.header && hit(r.top)) return { broken: "its header row" };
  if (d0 <= data.first && d1 >= data.last) return { broken: "every data row" };
  const range = shiftArea(r, { ...c, grow: null }) ?? r;
  return x.totals && hit(r.bottom) ? { range, untotalled: true } : { range };
}

/** A table's range through a line change of its sheet, or what the change breaks of it. */
export function moved(x: TableModel, c: HolderChange): Moved {
  if (c.axis === "row") return rowsMoved(x, c);
  const s = shiftArea(x.range, { ...c, grow: null });
  return s === null ? { broken: "every column" } : { range: s };
}

/** The splices that take what a table's part says of its totals row out of it. */
function untotalled(t: XmlTokens): XmlSplice[] {
  const list = childNamed(t, t.root, "tableColumns");
  const without = (el: number, names: readonly string[]): XmlSplice[] => names.flatMap((n) => attrRemoval(t, el, n) ?? []);
  return [
    ...without(t.root, ["totalsRowCount"]),
    ...(list === undefined ? [] : childrenNamed(t, list, "tableColumn")).flatMap((el) => [
      ...without(el, ["totalsRowLabel", "totalsRowFunction"]),
      ...childrenNamed(t, el, "totalsRowFormula").map((f) => removal(t, f)),
    ]),
  ];
}

/** The autoFilter of a table: the table less its totals row, kept so when it was so; else moved on its own. */
function autoFilter(p: TablePass, c: HolderChange, { range: next, untotalled: gone }: { readonly range: Area; readonly untotalled?: true }): void {
  const filter = childNamed(p.t, p.t.root, "autoFilter");
  const ref = filter === undefined ? null : attrAt(p.t, filter, "ref");
  const area = ref === null ? null : areaOfText(ref.value);
  if (filter === undefined || ref === null || area === null) return;
  const totals = p.table.totals ? 1 : 0;
  const plain = sameArea(area, { ...p.table.range, bottom: p.table.range.bottom - totals });
  const after = plain
    ? { ...next, bottom: next.bottom - (gone === true ? 0 : totals) }
    : shiftArea(area, { ...c, grow: null });
  const pass: Pass = {
    t: p.t,
    part: p.table.part,
    c,
    out: p.out,
    sheet: p.sheet.name,
    cells: p.sheet.cells.count,
  };
  if (after === null) {
    p.out.splice(p.table.part, removal(p.t, filter));
    return;
  }
  if (!sameArea(area, after))
    p.out.splice(p.table.part, attrSplice(p.t, filter, "ref", areaText(after)));
  filterColumns(pass, filter, area, after);
  const inner = childNamed(p.t, filter, "sortState");
  if (inner !== undefined) sortState(pass, inner);
  const outer = childNamed(p.t, p.t.root, "sortState");
  if (outer !== undefined) sortState(pass, outer);
}

/** The table's own range and columns through a line change on its sheet; a refusal when it cannot move. */
function lines(p: TablePass, c: HolderChange): RefusalReason | null {
  const x = p.table;
  const m = moved(x, c);
  const at = `table ${x.name}`;
  if ("broken" in m) {
    const own = { at, formula: `table ${x.name} at ${areaText(x.range)}, ${m.broken}`, reads: `${quoteSheet(p.sheet.name)}!${areaText(x.range)}`, label: null };
    // No table stands without them, whatever may break: one that goes whole is off the sheet by now (tables-gone.ts).
    if (c.breaks === true) return wouldBreak(c, [own]);
    p.out.broken.push(own);
    return null;
  }
  if (!sameArea(m.range, x.range)) {
    p.out.splice(x.part, attrSplice(p.t, p.t.root, "ref", areaText(m.range)));
    p.out.rewrites.push({ at, holder: "tables", now: areaText(m.range), where: null });
    if (c.delta > 0 && c.axis === "row" && underIt(x, c))
      p.out.widened.push({ at, from: areaText(x.range), to: areaText(m.range) });
  }
  if (m.untotalled === true) {
    p.out.splice(x.part, ...untotalled(p.t));
    for (const b of totalsReaders(p.book.model, x)) p.out.broken.push(b);
  }
  autoFilter(p, c, m);
  if (c.axis === "col") {
    const s = columnSplices(p.t, x, c);
    if (!Array.isArray(s)) return s;
    p.out.splice(x.part, ...s);
    if (c.delta < 0) for (const b of structuredReaders(p.book.model, x, c)) p.out.broken.push(b);
  }
  return null;
}

interface ColumnFormula {
  readonly text: string;
  readonly write: (next: string) => XmlSplice;
  readonly anchor: Area;
  readonly col: number;
  readonly calculated: boolean;
}

/** A column's calculated and totals formulas, each with the cell it is written for and the range it covers. */
function columnFormulas(p: TablePass): ColumnFormula[] {
  const list = childNamed(p.t, p.t.root, "tableColumns");
  if (list === undefined) return [];
  const data = dataOf(p.table);
  const r = p.table.range;
  return childrenNamed(p.t, list, "tableColumn").flatMap((el, i) => {
    const col = r.left + i;
    const out: ColumnFormula[] = [];
    for (const [local, top, bottom] of [
      ["calculatedColumnFormula", data.first, data.last],
      ["totalsRowFormula", r.bottom, r.bottom],
    ] as const) {
      const f = childNamed(p.t, el, local);
      const body = f === undefined ? null : textOf(p.t, f);
      if (body === null || body.text === "") continue;
      out.push({
        text: body.text,
        write: (next) => textSplice(body, next),
        anchor: { top, left: col, bottom, right: col },
        col,
        calculated: local === "calculatedColumnFormula",
      });
    }
    return out;
  });
}

/** The columns a column delete on the table's sheet takes, whose formulas go with them. */
function goneColumns(p: TablePass, c: AnyChange): readonly [number, number] | null {
  if ("kind" in c || c.axis !== "col" || c.delta > 0 || c.sheet !== p.sheet.key) return null;
  return deletedSpan(c);
}

interface Landing {
  readonly from: number;
  readonly to: number;
}

/** The row a calculated formula is written for after a row change of its sheet, and the table's first data row then;
 * null when they agree. They part when rows inserted at the first data row of a table with a header grow it. */
function relanded(p: TablePass, c: AnyChange): Landing | null {
  if ("kind" in c || c.axis !== "row" || c.sheet !== p.sheet.key) return null;
  const m = moved(p.table, c);
  const from = shiftLine(dataOf(p.table).first, c);
  if ("broken" in m || from === null) return null;
  const to = m.range.top + (p.table.header ? 1 : 0);
  return from === to ? null : { from, to };
}

/** A shifted calculated formula read from the new first data row; "off_sheet" when a reference leaves the sheet so,
 * which an insert's step would not refuse on its own (only a delete's broken references refuse there). */
function atFirstRow(
  r: FormulaShift,
  f: ColumnFormula,
  land: Landing | null,
): FormulaShift | "off_sheet" {
  if (!r.ok || !f.calculated || land === null) return r;
  const t = translateFormula(r.text, { row: land.from, col: f.col }, { row: land.to, col: f.col });
  if (t === null) return { ok: false, why: "unparsed" };
  if (t.offGrid > 0) return "off_sheet";
  return { ...r, text: t.text, changed: t.text !== f.text };
}

function formulas(p: TablePass, c: AnyChange): RefusalReason | null {
  const site = siteOf(p.book.model, p.sheet.key);
  const gone = goneColumns(p, c);
  const land = relanded(p, c);
  for (const f of columnFormulas(p)) {
    if (gone !== null && f.col >= gone[0] && f.col <= gone[1]) continue;
    const anchor = { row: f.anchor.top, col: f.anchor.left };
    const r = atFirstRow(
      "kind" in c
        ? tabFormula(f.text, site, c, tableSheets(p.book.model))
        : shiftRuleFormula(f.text, anchor, [f.anchor], site, c),
      f,
      land,
    );
    const at = `table ${p.table.name}: =${f.text}`;
    if (r === "off_sheet")
      return wouldBreak(c, [
        { at: `table ${p.table.name}`, formula: `=${f.text}`, reads: f.text, label: null },
      ]);
    if (!r.ok) {
      if (r.why === "three_d_reference") return threeD(c, [at]);
      if (r.why === "gone") continue;
      if (readsUnnamed(c, p.sheet.key) || namesSheet(f.text, changedName(p.book.model, c)))
        return formulaUnparsed(c, [at]);
      continue;
    }
    for (const ref of r.broken)
      p.out.broken.push({
        at: `table ${p.table.name}`,
        formula: `=${f.text}`,
        reads: ref,
        label: null,
      });
    if (!r.changed) continue;
    p.out.splice(p.table.part, f.write(r.text));
    p.out.rewrites.push({
      at: `table ${p.table.name}`,
      holder: "tables",
      now: `=${r.text}`,
      where: null,
    });
  }
  return null;
}

function rewrite(book: HolderBook, c: AnyChange): HolderResult {
  const out = new EditsBuilder();
  for (const sheet of book.model.sheets) {
    if ("kind" in c && c.kind === "delete_sheet" && sheet.key === c.sheet) continue;
    for (const table of sheet.tables) {
      const p: TablePass = { book, sheet, table, t: tokensOf(book.doc, table.part), out };
      const own = !("kind" in c) && c.sheet === sheet.key ? lines(p, c) : null;
      if (own !== null) return { refused: own };
      if ("kind" in c && c.kind === "rename_columns") out.splice(table.part, ...headingSplices(p.t, table, c));
      const refused = formulas(p, c);
      if (refused !== null) return { refused };
    }
  }
  return out.done();
}

export const tablesHolder: ReferenceHolder = {
  kind: "tables",
  ops: ["shift", "rename", "rename_columns", "delete_sheet"],
  rewrite,
};
