// Bands of a nested IF that leave out the very figure where one ends and the next begins, "under 80" and "over 80": 80
// itself gets what stands last in the formula, nothing or another band's word. Named where a row holds that figure.
import type { CellValue } from "@agentic-office/contracts";
import { formatA1, type CellAt, type RangeAt } from "@agentic-office/types";
import { childrenOf, inner, literalValue, Places } from "../../core/calc/index.ts";
import type { FormulaNode } from "../../core/formula/index.ts";
import { valueOf } from "../../core/regions/index.ts";
import type { CellModel, WorkbookModel } from "../../core/sml/index.ts";
import { treesIn } from "./book-lookups.ts";
import { cut, type Finding } from "./things.ts";

const TURNED: Readonly<Record<string, string>> = { "<": ">", ">": "<", "<=": ">=", ">=": "<=" };
/** Bounds that make bands: "over 0" and "under 0" alone leave out what is neither up nor down, and mean to. */
const BOUNDS = 2;

/** `worked`: what formulas without a value come to. */
export function bandsOpen(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string, worked: ReadonlyMap<CellModel, CellValue>): Finding[] {
  const places = new Places(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s]));
  const valueAt = (c: CellModel | null): CellValue | null => (c === null ? null : (worked.get(c) ?? valueOf(c)));
  const a1 = (r: RangeAt): string => formatA1(r, null);
  const found = treesIn(model, /\bIFS?\(/iu)
    .filter(({ cell }) => isNew(cell))
    .flatMap(({ cell, root, t }) => {
      const asked = new Map<string, { readonly at: RangeAt; readonly by: Map<number, Set<string>> }>();
      const walk = (n: FormulaNode): void => {
        if (n.kind === "binary" && /^(?:[<>]=?|=|<>)$/u.test(n.op)) {
          const [a, b] = [places.range(inner(n.left), t, cell.at), places.range(inner(n.right), t, cell.at)];
          const [x, y] = [literalValue(inner(n.left), t), literalValue(inner(n.right), t)];
          const [at, bound, op] = a !== null && y?.kind === "number" ? [a, y.n, n.op] : b !== null && x?.kind === "number" ? [b, x.n, TURNED[n.op] ?? n.op] : [null, 0, ""];
          if (at !== null && at.top === at.bottom && at.left === at.right) {
            const key = `${at.sheet} ${a1(at)}`;
            const own = asked.get(key) ?? { at, by: new Map<number, Set<string>>() };
            asked.set(key, own);
            own.by.set(bound, (own.by.get(bound) ?? new Set()).add(op));
          }
        }
        childrenOf(n).forEach(walk);
      };
      walk(root);
      return [...asked.values()].flatMap(({ at, by }) => {
        const held = valueAt(places.cell(at));
        // Under and over 0 are two states, and 0 is a third, "settled".
        const ops = held?.kind === "number" && held.n !== 0 && by.size >= BOUNDS ? by.get(held.n) : undefined;
        return held?.kind !== "number" || ops === undefined || ops.size !== 2 || !ops.has("<") || !ops.has(">") ? [] : [{ cell, at, n: held.n, gives: valueAt(cell) }];
      });
    });
  return [...Map.groupBy(found, ({ cell, n }) => `${cell.at.sheet} ${cell.at.col} ${n}`).values()].flatMap((all): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const { cell, at, n, gives } = first;
    const on = sheets.get(cell.at.sheet)?.name ?? "";
    const what = gives?.kind === "text" && gives.s !== "" ? `gives "${cut(gives.s, 24)}", what stands last in it` : gives?.kind === "number" ? `gives ${gives.n}, what stands last in it` : "shows nothing for it";
    return [
      {
        ...{ key: `bands open ${on} ${cell.at.col} ${n}`, at: cellsOn(on, all.map((f) => f.cell.at)), rank: 1 as const },
        seen: `${a1(at)} holds ${n}, and the formula asks for under ${n} and for over ${n} and never for ${n} itself: it ${what} (\`=${cut(cell.formula?.stored ?? "", 100)}\`)`,
        fix: `Write <= or >= at one of the two, so that ${n} has its band`,
      },
    ];
  });
}
