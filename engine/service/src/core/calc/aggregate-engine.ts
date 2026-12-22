// AGGREGATE, which IronCalc 0.9.1 lacks, handed to it as the function its number names over the numbers it counts: 9 is
// SUM and 15 SMALL, and its option passes over errors, hidden rows, and cells that are totals themselves (Microsoft's page
// of AGGREGATE). From 14 on it takes a list the formula works out, C2:C9/(A2:A9="x"), whose errors 6 leaves out.
import type { CellAt, RangeAt } from "@agentic-office/types";
import type { FormulaNode } from "../formula/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { productOf } from "./array-formulas.ts";
import { allCells } from "./cells.ts";
import type { HiddenRows } from "./hidden-rows.ts";
import { severalOf } from "./lift-engine.ts";
import type { Rewriting, Rule } from "./rewriting.ts";

/** Each number's function, by the name the engine knows; null for one it works out otherwise. */
const FUNCTIONS: readonly (string | null)[] = [
  "AVERAGE COUNT COUNTA MAX MIN PRODUCT STDEV STDEVP SUM VAR VARP MEDIAN".split(" "),
  [null],
  "LARGE SMALL PERCENTILE QUARTILE _xlfn.PERCENTILE.EXC _xlfn.QUARTILE.EXC".split(" "),
].flat();
/** The first number that takes a list the formula works out, and a place in it. */
const OF_A_LIST = 14;
const COUNTS: ReadonlySet<string> = new Set(["COUNT", "COUNTA"]);

const TOTALS = new Set(["SUBTOTAL", "AGGREGATE"]);

const refused = (what: string): string => `AGGREGATE ${what}`;

const within = (at: CellAt, r: RangeAt): boolean =>
  at.sheet === r.sheet && at.row >= r.top && at.row <= r.bottom && at.col >= r.left && at.col <= r.right;

/**
 * A list's numbers alone, or a 1 for each value counted; its errors too unless `skips` leaves them out. An error by
 * itself is what MAP gives for it, whatever its LAMBDA says, so one value is written inside it, a list of that one.
 */
function numbers(n: FormulaNode, r: Rewriting, fn: string, skips: boolean): string {
  const one = severalOf(n, r, true) === null;
  const v = one ? `(${r.text(n)})` : r.name();
  const counts = COUNTS.has(fn);
  const own = !counts ? `IF(ISNUMBER(${v}),${v},"")` : fn === "COUNT" ? `IF(ISNUMBER(${v}),1,0)` : `IF(ISBLANK(${v}),0,1)`;
  const each = `IF(ISERROR(${v}),${skips ? (counts ? "0" : '""') : v},${own})`;
  return one ? `_xlfn.MAP({1},_xlfn.LAMBDA(${r.name()},${each}))` : `_xlfn.MAP(${r.text(n)},_xlfn.LAMBDA(${v},${each}))`;
}

export function aggregateRule(model: WorkbookModel, hidden: HiddenRows): Rule {
  let totals: readonly CellAt[] | null = null;
  /** Why the cells the option passes over are left to Excel: rows out of view, or totals among the cells. */
  const passesOver = (ranges: readonly RangeAt[], option: number): string | null => {
    if (option % 2 === 1 && ranges.some((x) => hidden.of(x, "hidden").length > 0))
      return refused("over hidden rows, which its option passes over: write SUBTOTAL(109,…) there for a sum of the rows in view");
    if (option > 3) return null;
    totals ??= [...allCells(model)].flatMap((c) => (c.formula?.functions.some((f) => TOTALS.has(f)) === true ? [c.at] : []));
    return totals.some((at) => ranges.some((x) => within(at, x)))
      ? refused("over cells that hold a total themselves, which its option passes over: add up the totals with SUM")
      : null;
  };
  return (call, r) => {
    const [which, how, ...rest] = call.args;
    const [n, option] = [which == null ? null : r.typed(which), how == null ? { kind: "number", n: 0 } : r.typed(how)] as const;
    if (n?.kind !== "number" || option?.kind !== "number")
      return r.refuse(refused("whose function or option is worked out: write its number"));
    const fn = FUNCTIONS[Math.trunc(n.n) - 1] ?? null;
    if (fn === null) return r.refuse(refused(`of function ${String(n.n)}, which the engine lacks`));
    const ofAList = n.n >= OF_A_LIST;
    const [lists, k] = ofAList ? [rest.slice(0, 1), rest[1]] : [rest, undefined];
    if (lists.length === 0 || lists.includes(null) || (ofAList && k == null)) return null;
    if (k != null && (r.many(k) || r.listed(k))) return r.refuse(refused("for several places at once: write one a cell"));
    const given = lists.filter((a) => a !== null);
    const ranges = given.flatMap((a) => {
      const s = r.source(a);
      return s?.kind === "cells" ? [s.range] : [];
    });
    if (!ofAList && ranges.length < given.length)
      return r.refuse(refused("of cells a function gives, or of a list, which its functions 1 to 13 do not take: name the cells"));
    const why = passesOver(ranges, option.n);
    if (why !== null) return r.refuse(why);
    const skips = [2, 3, 6, 7].includes(option.n);
    const args = [...given.map((a) => numbers(a, r, fn, skips)), ...(k == null ? [] : [r.text(k)])].join(",");
    if (fn === "PRODUCT") return given.length === 1 ? productOf(args, r) : r.refuse(refused("of function 6 over several ranges"));
    return `${COUNTS.has(fn) ? "SUM" : fn}(${args})`;
  };
}
