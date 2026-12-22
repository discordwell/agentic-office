// The one formula of a table's column, kept in the table as its calculatedColumnFormula (ECMA-376 Part 1, 18.5.1.1),
// from which Excel fills the column in a row added to the table. Excel writes it as the column's first data row holds
// it, INT(H2/10) over G1:I4, and a cell that departs from it, a value typed over the formula, is marked nowhere: the
// column keeps its formula and the cell what it holds. So a column takes one where more than half of its filled data
// cells hold it, in a table the batch made or where the batch wrote each of them.
import type { CellAt, PartName } from "@agentic-office/types";
import { relativeForm, translateFormula } from "../formula/index.ts";
import { replaceParts, type PartEdit } from "../opc/index.ts";
import { childNamed, childrenNamed, removal, tokensOf } from "../refs/sheet-xml.ts";
import {
  readWorkbook,
  type CellModel,
  type FormulaInfo,
  type SheetModel,
  type TableModel,
} from "../sml/index.ts";
import { prefixOf, tagName } from "../xml/access.ts";
import { escapeText } from "../xml/escape.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { SheetDraft } from "./types.ts";

type Holder = CellModel & { readonly formula: FormulaInfo };
const holds = (c: CellModel): c is Holder =>
  c.role === "own" && c.formula !== null && c.formula.parsed && c.formula.storage !== "data_table";

const firstRow = (t: TableModel): number => t.range.top + (t.header ? 1 : 0);

/** The filled cells of a table's column between its header and its totals row. */
function filled(sheet: SheetModel, t: TableModel, col: number): CellModel[] {
  const out: CellModel[] = [];
  for (let row = firstRow(t); row <= t.range.bottom - (t.totals ? 1 : 0); row++) {
    const c = sheet.cells.get(row, col);
    if (c !== undefined && c.input.kind !== "empty") out.push(c);
  }
  return out;
}

/** The cells that hold the formula more than half of `cells` hold; none where no formula is so. */
function alike(cells: readonly CellModel[]): Holder[] {
  const forms = Map.groupBy(cells.filter(holds), (c) => c.formula.relative);
  return [...forms.values()].find((same) => same.length * 2 > cells.length) ?? [];
}

/** A column's formula, and whether each cell holds it as an array formula of its own. */
interface Calculated {
  readonly text: string;
  readonly array: boolean;
}

/** The formula the batch gives a table's column, as its first data row holds it; null to leave the column as it is. */
function formulaFor(
  sheet: SheetModel,
  t: TableModel,
  k: number,
  mine: (c: CellModel) => boolean,
): Calculated | null {
  const col = t.range.left + k;
  const same = alike(filled(sheet, t, col));
  const from = same[0];
  if (from === undefined || !same.every(mine)) return null;
  const first = { row: firstRow(t), col };
  const old = t.columns[k]?.calculated ?? null;
  if (old !== null && relativeForm(old, first) === from.formula.relative) return null;
  const moved = translateFormula(from.formula.stored, from.at, first);
  return moved === null || moved.offGrid > 0 ? null : { text: moved.text, array: from.formula.spill !== null };
}

/** A formula of a tableColumn set in place of the one there, else as its first child, a total's after the column's own. */
export function formulaSplices(
  t: XmlTokens,
  el: number,
  local: "calculatedColumnFormula" | "totalsRowFormula",
  formula: Calculated,
): XmlSplice[] {
  const tag = tagName(t, el);
  const p = prefixOf(tag) === "" ? "" : `${prefixOf(tag)}:`;
  const array = formula.array ? ' array="1"' : "";
  const text = `<${p}${local}${array}>${escapeText(formula.text)}</${p}${local}>`;
  const old = childNamed(t, el, local);
  if (old !== undefined) return [{ ...removal(t, old), text }];
  const own = local === "totalsRowFormula" ? childNamed(t, el, "calculatedColumnFormula") : undefined;
  if (own !== undefined) {
    const { to } = removal(t, own);
    return [{ from: to, to, text }];
  }
  const end = t.start[el + 1] ?? t.source.length;
  return t.source.slice(end - 2, end) === "/>"
    ? [{ from: end - 2, to: end, text: `>${text}</${tag}>` }]
    : [{ from: end, to: end, text }];
}

/** The tables of `book` with the formula of each column the batch made one of, by its new tables and written cells. */
export function calculatedColumns(
  book: SheetDraft,
  made: ReadonlySet<PartName>,
  written: readonly CellAt[],
): { readonly book: SheetDraft; readonly parts: readonly PartName[] } | string {
  const edits: PartEdit[] = [];
  for (const sheet of book.model.sheets) {
    const wrote = Map.groupBy(written.filter((w) => w.sheet === sheet.key), (w) => w.col);
    for (const table of sheet.tables) {
      const formulas = table.columns.map((_, k) => {
        if (made.has(table.part)) return formulaFor(sheet, table, k, () => true);
        const rows = new Set(wrote.get(table.range.left + k)?.map((w) => w.row));
        return rows.size === 0 ? null : formulaFor(sheet, table, k, (c) => rows.has(c.at.row));
      });
      if (formulas.every((f) => f === null)) continue;
      const t = tokensOf(book.doc, table.part);
      const list = childNamed(t, t.root, "tableColumns");
      const columns = list === undefined ? [] : childrenNamed(t, list, "tableColumn");
      const splices = columns.flatMap((el, k) => {
        const f = formulas[k] ?? null;
        return f === null ? [] : formulaSplices(t, el, "calculatedColumnFormula", f);
      });
      edits.push({ part: table.part, text: spliceXml(t.source, splices) });
    }
  }
  if (edits.length === 0) return { book, parts: [] };
  const r = replaceParts(book.doc, edits);
  if (!r.ok) return `calculated_columns: ${r.refusal.detail}`;
  const read = readWorkbook(r.doc);
  if (!read.ok) return `reread: ${read.refusal.detail}`;
  return { book: { doc: r.doc, model: read.model }, parts: edits.map((e) => e.part) };
}
