// A lookup, or a sum by a test, whose two ranges begin a row or two apart: `INDEX(B2:B11, MATCH(x, A1:A11, 0))` gives
// what stands in the row under the one it finds, and `SUMIF(C2:C11, x, D3:D12)` adds up other rows than those it picks.
// Each figure looks like one of its kind. Where labels stand over their values, the row's own cell is empty: such a
// formula reads the next row knowingly, as `SUM(B3:INDEX(B3:B9, MATCH(x, A4:A9, 0)))` does, which adds up what stands
// before the row it finds.
import { formatA1, type CellAt, type RangeAt } from "@agentic-office/types";
import { inner, Places } from "../../core/calc/index.ts";
import { functionName, type FormulaNode } from "../../core/formula/index.ts";
import { isFilled } from "../../core/regions/index.ts";
import type { CellModel, WorkbookModel } from "../../core/sml/index.ts";
import { callsIn, type Call } from "./book-lookups.ts";
import type { Finding } from "./things.ts";

const LOOKS = /(?:MATCH|LOOKUP|IFS?)\(/iu;
/** Rows by which two ranges of one list are put apart by a slip: a heading or two. */
const APART = 3;
/** The share of the rows picked by that hold a value of their own, and how many they are at least. */
const [MOST, LEAST] = [0.8, 3];
/** Rows looked at. */
const LONG = 2000;
/** A cell that is found as the end of a range. */
const ENDS = /:\s*(?:INDEX|XLOOKUP)\(|\)\s*:/iu;

interface Pair {
  /** The rows it picks by, and those it takes from. */
  readonly by: RangeAt;
  readonly from: RangeAt;
  readonly isSum: boolean;
}

/** The ranges of a call that go row by row together, those it picks by first. */
function pairsOf({ name, args, t, cell }: Call, places: Places): Pair[] {
  const rangeOf = (n: FormulaNode | null | undefined): RangeAt | null => (n == null ? null : places.range(inner(n), t, cell.at));
  const pair = (by: FormulaNode | null | undefined, from: FormulaNode | null | undefined, isSum = false): Pair[] => {
    const [a, b] = [rangeOf(by), rangeOf(from)];
    return a === null || b === null ? [] : [{ by: a, from: b, isSum }];
  };
  if (name === "INDEX") {
    const row = args[1] == null ? null : inner(args[1]);
    return row?.kind === "call" && functionName(row.name) === "MATCH" ? pair(row.args[1], args[0]) : [];
  }
  if (name === "XLOOKUP" || name === "LOOKUP") return pair(args[1], args[2]);
  if (name === "SUMIF" || name === "AVERAGEIF") return pair(args[0], args[2], true);
  if (name === "SUMIFS" || name === "AVERAGEIFS" || name === "MAXIFS" || name === "MINIFS") return args.flatMap((a, k) => (k % 2 === 1 ? pair(a, args[0], true) : []));
  return [];
}

/** A line for the formulas written alike. `cellsOn` says cells as a person does. */
export function rangesApart(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string): Finding[] {
  const places = new Places(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  /** Whether the rows picked by hold values of their own in the column taken from. */
  const isOneList = ({ by, from }: Pair): boolean => {
    const cells = sheets.get(by.sheet)?.cells;
    const own = cells?.rowNumbers().filter((r) => r >= Math.max(by.top, from.top) && r <= Math.min(by.bottom, from.bottom)).slice(0, LONG).filter((r) => isFilled(cells.get(r, by.left))) ?? [];
    return own.length >= LEAST && own.filter((r) => isFilled(cells?.get(r, from.left))).length >= own.length * MOST;
  };
  const found = callsIn(model, LOOKS, isNew).filter((c) => !ENDS.test(c.cell.formula?.stored ?? "")).flatMap((c) =>
    pairsOf(c, places).flatMap((p) => {
      const off = p.from.top - p.by.top;
      const isDown = p.by.left === p.by.right && p.by.top !== p.by.bottom && p.from.top !== p.from.bottom;
      // The next sailing after a time is found in one column, a row further down.
      return isDown && p.by.left !== p.from.left && p.by.sheet === p.from.sheet && off !== 0 && Math.abs(off) <= APART && isOneList(p) ? [{ c, p, off }] : [];
    }),
  );
  return [...Map.groupBy(found, ({ c, p, off }) => `${c.cell.at.sheet} ${c.name} ${p.by.sheet} ${p.by.left} ${p.from.left} ${off}`).values()].flatMap((all): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const { c, p, off } = first;
    const cells = [...new Set(all.flatMap((f) => f.c.cells.map((x) => x.at)))];
    const one = cells.length === 1;
    const [on, name] = [sheets.get(c.cell.at.sheet)?.name ?? "", sheets.get(p.by.sheet)?.name ?? ""];
    const rows = Math.abs(off) === 1 ? "one row" : `${Math.abs(off)} rows`;
    const a1 = (r: RangeAt): string => formatA1(r, null);
    const where = p.by.sheet === c.cell.at.sheet ? "" : ` of "${name}"`;
    const does = p.isSum
      ? `${one ? "it picks" : "they pick"} the rows by ${a1(p.by)}${where} and ${one ? "takes" : "take"} the figures from ${a1(p.from)}`
      : `${one ? "it looks" : "they look"} in ${a1(p.by)}${where} and ${one ? "takes" : "take"} the value from ${a1(p.from)}`;
    return [
      {
        ...{ key: `ranges apart ${on} ${c.name} ${name} ${p.by.left} ${p.from.left} ${off}`, at: cellsOn(on, cells), rank: 1 as const },
        seen: `${does}, which begins ${rows} ${off > 0 ? "lower" : "higher"}: ${p.isSum ? "the figures are" : one ? "the value is" : "each value is"} from ${rows} ${off > 0 ? "under" : "over"} the ${p.isSum ? "rows" : "row"} it finds (\`=${c.cell.formula?.stored ?? ""}\`)`,
        fix: "Have both ranges begin in the same row and end in the same row",
      },
    ];
  });
}
