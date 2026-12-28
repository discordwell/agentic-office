// The Excel tables of a chart's workbook kept true to the cells a write gives them: PowerPoint's chart data sheet holds
// its block in a table, whose header names must equal its header cells or Excel repairs the file. A table over the
// block a chart write moved takes the block's new range; each column takes its header cell's text.
import { formatA1, type Area } from "@agentic-office/types";
import type { OpenDocument } from "@agentic-office/contracts";
import { partXml, type PartEdit } from "../opc/index.ts";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { attributesOf, childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { cellPoint } from "./data.ts";

/** A block a chart write moved: tables over `from` exactly take `to`. */
export interface BlockMove {
  readonly sheet: string;
  readonly from: Area;
  readonly to: Area;
}

const same = (a: Area, b: Area): boolean =>
  a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right;

/** The range of a table after the write: that of the block it was over, where the write moved that. */
const rangeAfter = (sheet: SheetModel, range: Area, moves: readonly BlockMove[]): Area =>
  moves.find((m) => m.sheet === sheet.name && same(m.from, range))?.to ?? range;

/** A table's head that a write leaves empty, and the words Excel gives such a one. */
interface HeadCell {
  readonly sheet: SheetModel;
  readonly row: number;
  readonly col: number;
  readonly name: string;
}

/**
 * The heads that the write empties, as where a series goes and its column stays in the table; or why a table cannot have
 * the heads it is given: no two of a table's are alike but for case, and none is empty.
 */
export function headCells(model: WorkbookModel, given: ReadonlyMap<string, string | number | null>, moves: readonly BlockMove[]): HeadCell[] | string {
  const out: HeadCell[] = [];
  for (const sheet of model.sheets)
    for (const table of sheet.tables) {
      if (!table.header) continue;
      const { top: row, left, right } = rangeAfter(sheet, table.range, moves);
      const heads = Array.from({ length: right - left + 1 }, (_, k) => {
        const key = `${sheet.name}|${row}|${left + k}`;
        const v = given.has(key) ? given.get(key) : cellPoint(sheet.cells.get(row, left + k));
        return { col: left + k, given: given.has(key), text: String(v ?? ""), empty: v === null || v === undefined };
      });
      if (heads.some((h) => h.given && h.text === "" && !h.empty)) return "a table there heads each column with a name, and one here is empty";
      const alike = heads.find((h, k) => h.text !== "" && heads.some((x, j) => j < k && (h.given || x.given) && x.text.toLowerCase() === h.text.toLowerCase()));
      if (alike !== undefined) {
        const said = heads.filter((h) => h.text.toLowerCase() === alike.text.toLowerCase()).map((h) => `"${h.text}"`);
        return `a table there heads each column with a name of its own, whatever the capitals, and ${said.join(" and ")} are one`;
      }
      const names = new Set(heads.map((h) => h.text.toLowerCase()));
      for (const h of heads.filter((x) => x.given && x.empty)) {
        let n = h.col - left + 1;
        while (names.has(`column${n}`)) n++;
        names.add(`column${n}`);
        out.push({ sheet, row, col: h.col, name: `Column${n}` });
      }
    }
  return out;
}

/** The header texts of a table over `range`, each unique, a cell the write gave first. */
function headerNames(
  sheet: SheetModel,
  range: Area,
  given: ReadonlyMap<string, string | number | null>,
): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  for (let col = range.left; col <= range.right; col++) {
    const key = `${sheet.name}|${range.top}|${col}`;
    const v = given.has(key) ? given.get(key) : cellPoint(sheet.cells.get(range.top, col));
    let name =
      v === null || v === undefined || v === "" ? `Column${col - range.left + 1}` : String(v);
    for (let k = 2; seen.has(name.toLowerCase()); k++) name = `${String(v ?? "Column")}${k}`;
    seen.add(name.toLowerCase());
    out.push(name);
  }
  return out;
}

function attrSplice(t: XmlTokens, el: number, name: string, value: string): XmlSplice[] {
  const a = attributesOf(t, el).find((x) => x.name === name);
  return a === undefined
    ? []
    : [{ from: a.valueStart, to: a.valueEnd, text: escapeAttribute(value, '"') }];
}

/** The table parts to rewrite, or why a table cannot follow its cells. */
export function tableEdits(
  doc: OpenDocument,
  model: WorkbookModel,
  given: ReadonlyMap<string, string | number | null>,
  moves: readonly BlockMove[],
): PartEdit[] | string {
  const out: PartEdit[] = [];
  for (const sheet of model.sheets)
    for (const table of sheet.tables) {
      const range = rangeAfter(sheet, table.range, moves);
      const names = table.header
        ? headerNames(sheet, range, given)
        : table.columns.map((c) => c.name);
      const unchanged =
        same(range, table.range) &&
        names.length === table.columns.length &&
        names.every((n, i) => n === table.columns[i]?.name);
      if (unchanged) continue;
      if (table.totals || table.columns.some((c) => c.calculated !== null))
        return `table ${table.name} has a totals row or calculated columns`;
      const read = partXml(doc, table.part);
      if (read?.ok !== true) return `table ${table.name} does not read`;
      const t = read.xml.tokens;
      const ref = formatA1(range, null);
      const splices: XmlSplice[] = [...attrSplice(t, t.root, "ref", ref)];
      for (const k of childElements(t, t.root)) {
        const local = localName(tagName(t, k));
        if (local === "autoFilter") splices.push(...attrSplice(t, k, "ref", ref));
        if (local !== "tableColumns") continue;
        const p = tagName(t, k).slice(0, tagName(t, k).length - local.length);
        const cols = names
          .map((n, i) => `<${p}tableColumn id="${i + 1}" name="${escapeAttribute(n, '"')}"/>`)
          .join("");
        splices.push({
          ...elementRange(t, k),
          text: `<${p}tableColumns count="${names.length}">${cols}</${p}tableColumns>`,
        });
      }
      out.push({ part: table.part, text: spliceXml(t.source, splices) });
    }
  return out;
}
