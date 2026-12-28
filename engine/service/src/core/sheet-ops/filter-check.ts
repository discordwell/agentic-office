// Whether a format op may put filter buttons on the sheet, move them or take them off: it names the range the file holds, and one
// range to move them to or none; that range meets no table, whose filter buttons are its own; and no row the filter's
// criteria hide is left hidden with no criterion over it, as a range that leaves out a criterion's column or a hidden
// row would leave it. Rows hidden where the filter holds no criterion were hidden by hand, and stay as they are.
import { least, most } from "../extent.ts";
import type { OpenDocument, RefusalReason } from "@agentic-office/contracts";
import { columnLetters, formatA1, type Area, type RuleMove } from "@agentic-office/types";
import { attrAt, childNamed, childrenNamed, roundTokens } from "../refs/sheet-xml.ts";
import type { SheetModel } from "../sml/index.ts";
import { childElements } from "../xml/index.ts";

const invalid = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});
const a1 = (a: Area): string => formatA1(a, null);
const meets = (a: Area, b: Area): boolean =>
  a.left <= b.right && b.left <= a.right && a.top <= b.bottom && b.top <= a.bottom;

/** "3 to 4, 6": rows in runs. */
export function rowsText(rows: readonly number[]): string {
  const runs: [number, number][] = [];
  for (const r of rows) {
    const last = runs.at(-1);
    if (last !== undefined && last[1] === r - 1) last[1] = r;
    else runs.push([r, r]);
  }
  return runs.map(([a, b]) => (a === b ? `${a}` : `${a} to ${b}`)).join(", ");
}

/** The columns whose filter column holds a criterion: any child, as filters, customFilters, top10 or dynamicFilter. */
function criteriaColumns(doc: OpenDocument, sheet: SheetModel, f: Area): number[] {
  if (sheet.part === null) return [];
  const t = roundTokens(doc, sheet.part);
  const filter = childNamed(t, t.root, "autoFilter");
  if (filter === undefined) return [];
  return childrenNamed(t, filter, "filterColumn").flatMap((fc) => {
    const id = Number(attrAt(t, fc, "colId")?.value ?? Number.NaN);
    return Number.isInteger(id) && childElements(t, fc).length > 0 ? [f.left + id] : [];
  });
}

/** The rows the criteria of the sheet's filter hide: none where it holds no criterion, as a person hid them by hand. */
export function filteredOut(doc: OpenDocument, sheet: SheetModel): number[] {
  const f = sheet.autoFilter;
  if (f === null || criteriaColumns(doc, sheet, f).length === 0) return [];
  const out: number[] = [];
  for (let r = f.top + 1; r <= f.bottom; r++) if (sheet.rows.get(r)?.hidden === true) out.push(r);
  return out;
}

/** A move that would leave rows the criteria hide outside them: the rows, and a range that keeps them. */
function strands(
  doc: OpenDocument,
  sheet: SheetModel,
  from: Area,
  to: Area,
  k: number,
): RefusalReason | null {
  const criteria = criteriaColumns(doc, sheet, from);
  const hidden = filteredOut(doc, sheet);
  if (hidden.length === 0) return null;
  const dropped = criteria.filter((c) => c < to.left || c > to.right);
  const out = hidden.filter((r) => r <= to.top || r > to.bottom);
  if (dropped.length === 0 && out.length === 0) return null;
  const keeps: Area = {
    top: out.some((r) => r <= to.top) ? Math.min(to.top, from.top) : to.top,
    left: least(dropped, to.left),
    right: most(dropped, to.right),
    bottom: most(out, to.bottom),
  };
  const left =
    dropped.length > 0
      ? `the criterion on column ${dropped.map(columnLetters).join(", ")}`
      : `${out.length === 1 ? "row" : "rows"} ${rowsText(out)}`;
  return invalid(
    `rules[${k}].to`,
    `rows ${rowsText(hidden)} of ${a1(from)} are hidden by its filter's criteria, and ${a1(to)} leaves out ${left}: rows would stay hidden with no criterion to show them`,
    `a range that keeps them under the filter, as ${a1(keeps)}`,
  );
}

/** Why the filter buttons may not move as `r` asks, or null. */
export function filterRefusal(
  doc: OpenDocument,
  sheet: SheetModel,
  r: RuleMove,
  k: number,
): RefusalReason | null {
  const f = sheet.autoFilter;
  const [from, to] = [r.from[0], r.to[0]];
  // None named: the sheet's own, wherever they are, or new ones.
  const named = r.from.length === 0 || (r.from.length === 1 && f !== null && from !== undefined && a1(from) === a1(f));
  if (!named)
    return invalid(
      `rules[${k}]`,
      `${sheet.name} has no filter buttons on ${r.from.map(a1).join(" ")}`,
      "the filter's range as the file holds it",
    );
  if (r.to.length === 0) return null;
  if (to === undefined || r.to.length !== 1)
    return invalid(
      `rules[${k}].to`,
      `${r.to.length} ranges`,
      "the one range the filter buttons cover",
    );
  const table = sheet.tables.find((t) => meets(t.range, to));
  if (table !== undefined) {
    const t = table.range;
    const clear: Area | null =
      t.left > to.left
        ? { ...to, right: t.left - 1 }
        : t.top > to.top + 1
          ? { ...to, bottom: t.top - 1 }
          : null;
    const free = clear !== null && !sheet.tables.some((x) => meets(x.range, clear));
    return invalid(
      `rules[${k}].to`,
      `${a1(to)} meets table ${table.name} on ${a1(t)}, which has filter buttons of its own`,
      `a range that meets no table${free && clear !== null ? `, as ${a1(clear)}` : ""}; ${table.name}'s own buttons filter its rows`,
    );
  }
  return f === null ? null : strands(doc, sheet, f, to, k);
}
