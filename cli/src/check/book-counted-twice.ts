// A total whose range holds the total of some of its own rows: a grand total over a list and its subtotals adds each
// figure twice, and it stands there in the look of a right one. An average, a middle, a largest value or a count whose
// range holds a total of the others takes that for one figure more.
import type { BookRead, Finding } from "@agentic-office/service/ao/check";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import { formatA1, type Area } from "@agentic-office/types";
import { cellsOn } from "./book-places.ts";
import { fresh, type BookLook } from "./parts.ts";

/** One function over one range of its own sheet, "=SUM(C2:C5)", "=AVERAGE(C2:C5)". */
interface Sum {
  readonly cell: CellModel;
  readonly of: Area;
  /** SUBTOTAL leaves out the cells of its range that are SUBTOTALs themselves. */
  readonly leaves: boolean;
  /** Whether it adds its figures up, and not looks at each. */
  readonly adds: boolean;
  /** Whether the formula goes on with it: such a cell is no total of its range. */
  readonly isPart: boolean;
}
const SUM = /^\s*(?:(SUM|AVERAGE|MEDIAN|MAX|COUNT)\(|SUBTOTAL\(\s*(?:10)?9\s*,)[^(),]*\)\s*$/iu;
/** A sum that a formula goes on with, "=SUM(C2:C12)*1.2"; one that is halved, or from which something is taken, may leave the total out by that. */
const WITHIN = /(?<![\p{L}\p{N}_.])SUM\(([^(),]*)\)/giu;
const LESS = /-|\/\s*2(?![\d.])|\*\s*(?:0?\.5(?!\d)|50%)|(?<![\d.])0?\.5\s*\*/u;

const isIn = (a: Area, b: Area): boolean => a.top >= b.top && a.bottom <= b.bottom && a.left >= b.left && a.right <= b.right;
const cellArea = ({ at }: CellModel): Area => ({ top: at.row, bottom: at.row, left: at.col, right: at.col });
const a1 = (a: Area): string => formatA1(a, null);

function sumsOn(sheet: SheetModel): Sum[] {
  return sheet.cells.rowNumbers().flatMap((r) =>
    sheet.cells.row(r).flatMap((cell): Sum[] => {
      const read = SUM.exec(cell.formula?.stored ?? "");
      const stored = cell.formula?.stored ?? "";
      const [within, second] = read === null && !LESS.test(stored) ? [...stored.matchAll(WITHIN)] : [];
      if (within !== undefined && second === undefined) {
        const [from, to] = [within.index, within.index + within[0].length];
        const own = cell.formula?.refs.find((r) => r.span[0] >= from && r.span[1] <= to);
        return own?.kind === "range" && own.sheet === null ? [{ cell, of: own.range, leaves: false, adds: true, isPart: true }] : [];
      }
      const [ref, more] = cell.formula?.refs ?? [];
      return read === null || ref?.kind !== "range" || ref.sheet !== null || more !== undefined ? [] : [{ cell, of: ref.range, leaves: read[1] === undefined, adds: /^(?:SUM)?$/iu.test(read[1] ?? ""), isPart: false }];
    }),
  );
}

/** The first sum each one of a sheet counts beside what that adds up itself, by the column they stand in. */
function twiceOn(sheet: SheetModel): { readonly outer: Sum; readonly inner: Sum }[] {
  const all = sumsOn(sheet);
  const byColumn = Map.groupBy(all, (s) => s.cell.at.col);
  return all.flatMap((outer) => {
    const columns = Array.from({ length: Math.min(outer.of.right - outer.of.left + 1, sheet.used?.right ?? 0) }, (_, k) => byColumn.get(outer.of.left + k) ?? []);
    const inner = columns.flat().find((s) => s.adds && !s.isPart && s !== outer && !(s.leaves && outer.leaves) && isIn(cellArea(s.cell), outer.of) && isIn(s.of, outer.of) && (outer.adds || !isIn(cellArea(s.cell), s.of)));
    return inner === undefined || isIn(cellArea(outer.cell), outer.of) ? [] : [{ outer, inner }];
  });
}

/** One line for the totals of a row or a column that are written alike. */
export const countedTwice = (at: BookLook): Finding[] =>
  fresh(at, ({ model }: BookRead) =>
    model.sheets.flatMap((sheet) =>
      [...Map.groupBy(twiceOn(sheet), ({ outer }) => outer.cell.formula?.relative ?? "")].flatMap(([relative, all]) =>
        all.slice(0, 1).map(({ outer, inner }): Finding => ({
          key: `counted twice ${sheet.name} ${relative}`,
          at: cellsOn(sheet.name, all.map((t) => t.outer.cell.at)),
          seen: outer.adds
            ? `\`=${outer.cell.formula?.stored ?? ""}\` counts ${a1(cellArea(inner.cell))} too, which is itself the sum of ${a1(inner.of)}: those figures are in it twice`
            : `\`=${outer.cell.formula?.stored ?? ""}\` takes ${a1(cellArea(inner.cell))} for one of the figures, which is the sum of ${a1(inner.of)}`,
          fix: outer.adds ? "Add up the rows or their totals, not both" : "Leave the total out of its range",
          rank: 1,
        })),
      ),
    ),
  );
