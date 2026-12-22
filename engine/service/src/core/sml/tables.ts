// An Excel table part (ECMA-376 Part 1): its name, range, header and totals rows, and each column with its
// calculated and totals formulas. Structured references name a table by displayName, so that is its name here.
import type { PartName, SheetKey } from "@agentic-office/types";
import { textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { TableModel } from "./model.ts";
import { areaOf, onSheet } from "./ranges.ts";
import { decodeXstring } from "./strings.ts";
import { attr, int, isEl, kid, kids } from "./xml.ts";

export function readTable(
  t: XmlTokens,
  part: PartName,
  sheet: SheetKey,
  query: string | null,
): TableModel | string {
  if (!isEl(t, t.root, "table")) return `${part} is not a table part`;
  const range = areaOf(attr(t, t.root, "ref"));
  const name = attr(t, t.root, "displayName") ?? attr(t, t.root, "name");
  if (range === null || name === undefined) return `${part}: a table without ref or name`;
  const list = kid(t, t.root, "tableColumns");
  const columns = (list === undefined ? [] : kids(t, list, "tableColumn")).map((c) => {
    const calc = kid(t, c, "calculatedColumnFormula");
    const total = kid(t, c, "totalsRowFormula");
    const fn = attr(t, c, "totalsRowFunction") ?? "none";
    return {
      id: int(attr(t, c, "id")) ?? 0,
      // Excel writes a heading's line break here as _x000a_; its cell, and a formula that names it, hold the break.
      name: decodeXstring(attr(t, c, "name") ?? ""),
      calculated: calc === undefined ? null : textContent(t, calc),
      totalsFunction: fn === "none" ? null : fn,
      totalsFormula: total === undefined ? null : textContent(t, total),
    };
  });
  const info = kid(t, t.root, "tableStyleInfo");
  const cols = list === undefined ? [] : kids(t, list, "tableColumn");
  return {
    name,
    part,
    range: onSheet(sheet, range),
    style: (info === undefined ? undefined : attr(t, info, "name")) ?? null,
    query,
    namesTotal: cols.map(
      (c) =>
        (attr(t, c, "totalsRowFunction") ?? "none") !== "none" ||
        attr(t, c, "totalsRowLabel") !== undefined ||
        kid(t, c, "totalsRowFormula") !== undefined,
    ),
    header: (int(attr(t, t.root, "headerRowCount")) ?? 1) > 0,
    totals: (int(attr(t, t.root, "totalsRowCount")) ?? 0) > 0,
    columns,
  };
}
