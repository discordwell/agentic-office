// A table's totals row (ECMA-376 Part 1, 18.5.1.2 and 18.5.1.3): its last row, which Table[Column], its filter and its
// column formulas leave out. The table's part says what each cell of it holds, a label or a formula, and Excel opens a
// file where they part only with a repair. A last row that totals the rows above it, which the batch wrote or made a
// table over, is made that row; and a cell the batch writes in such a row is said in the part too.
import type { RefusalReason } from "@agentic-office/contracts";
import type { CellAt, PartName, SheetKey } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import { areaOfText, areaText, attrAt, attrRemoval, attrSplice, childNamed, childrenNamed, removal, tokensOf } from "../refs/sheet-xml.ts";
import { written } from "../refs/step.ts";
import type { CellModel, SheetModel, TableModel } from "../sml/index.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { formulaSplices } from "./calculated.ts";
import { lastRowTotals } from "./table-totals.ts";
import type { SheetDraft } from "./types.ts";

export interface TotalsRow {
  readonly sheet: SheetKey;
  readonly table: string;
  readonly row: number;
}
export interface TotalsRows {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  /** The tables that have one now and had none. */
  readonly made: readonly TotalsRow[];
}

/** A text as the part holds it: a line break as _x000a_ (ST_Xstring). */
const xstring = (s: string): string => s.replaceAll("\n", "_x000a_");

/** The splices that say in a tableColumn what its totals cell holds; none for a figure, which it has no form for. */
function columnSplices(t: XmlTokens, el: number, c: CellModel | undefined): XmlSplice[] {
  const without = (name: string): XmlSplice[] => {
    const cut = attrRemoval(t, el, name);
    return cut === null ? [] : [cut];
  };
  const old = childNamed(t, el, "totalsRowFormula");
  const noFormula = old === undefined ? [] : [removal(t, old)];
  if (c?.formula != null)
    return [
      ...without("totalsRowLabel"),
      attrSplice(t, el, "totalsRowFunction", "custom"),
      ...formulaSplices(t, el, "totalsRowFormula", { text: c.formula.stored, array: c.formula.spill !== null }),
    ];
  if (c?.input.kind === "text")
    return [...without("totalsRowFunction"), attrSplice(t, el, "totalsRowLabel", xstring(c.input.s)), ...noFormula];
  return c === undefined || c.input.kind === "empty"
    ? [...without("totalsRowFunction"), ...without("totalsRowLabel"), ...noFormula]
    : [];
}

/** The splices that make the table's last row its totals row, its columns apart. */
function rowSplices(t: XmlTokens, table: TableModel): XmlSplice[] {
  const shown = attrRemoval(t, t.root, "totalsRowShown");
  const filter = childNamed(t, t.root, "autoFilter");
  const ref = filter === undefined ? null : attrAt(t, filter, "ref");
  const area = ref === null ? null : areaOfText(ref.value);
  const over = filter !== undefined && area !== null && area.bottom === table.range.bottom;
  return [
    attrSplice(t, t.root, "totalsRowCount", "1"),
    ...(shown === null ? [] : [shown]),
    ...(over ? [attrSplice(t, filter, "ref", areaText({ ...area, bottom: area.bottom - 1 }))] : []),
  ];
}

export interface TotalsAsk {
  /** The tables the batch made. */
  readonly made: ReadonlySet<PartName>;
  /** The cells it gave a value, a formula or nothing. */
  readonly wrote: readonly CellAt[];
  /** The formula cells whose ranges grew over the rows it put in. */
  readonly grown: readonly CellAt[];
}

/** The book with the totals rows of the tables the batch made or wrote in the last row of. */
export function totalsRows(book: SheetDraft, { made, wrote, grown }: TotalsAsk): TotalsRows | RefusalReason {
  const edits: PartEdit[] = [];
  const now: TotalsRow[] = [];
  const edited = (s: SheetModel, x: TableModel): void => {
    const row = x.range.bottom;
    const colsOf = (cells: readonly CellAt[]): number[] =>
      cells.flatMap((w) => (w.sheet === s.key && w.row === row ? [w.col - x.range.left] : []));
    const typed = colsOf(wrote).filter((k) => k in x.columns);
    const fresh = (made.has(x.part) || typed.length > 0) && lastRowTotals(s, x)?.length === 0;
    const inIt = new Set(x.totals ? [...typed, ...colsOf(grown)] : []);
    if (!fresh && inIt.size === 0) return;
    const t = tokensOf(book.doc, x.part);
    const list = childNamed(t, t.root, "tableColumns");
    const splices = (list === undefined ? [] : childrenNamed(t, list, "tableColumn")).flatMap((el, k) =>
      fresh || inIt.has(k) ? columnSplices(t, el, s.cells.get(row, x.range.left + k)) : [],
    );
    edits.push({ part: x.part, text: spliceXml(t.source, [...(fresh ? rowSplices(t, x) : []), ...splices]) });
    if (fresh) now.push({ sheet: s.key, table: x.name, row });
  };
  for (const s of book.model.sheets) for (const x of s.tables) edited(s, x);
  const next = written(book, edits, "totals_row");
  return "code" in next ? next : { book: next, parts: edits.map((e) => e.part), made: now };
}
