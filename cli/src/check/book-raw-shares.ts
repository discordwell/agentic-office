// Shares and percents that a change wrote with no number format: "0.442622950820" under "Share of 61", where the same
// heading further down stands over 42.1%. A script formats the blocks it remembers.
import type { Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import { formatKind, type CellModel, type CellValue, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { sheetsNow } from "@agentic-office/service/ao/check";
import { blocksOf, codeOf, oldOf, plain, workedValues } from "./book-columns.ts";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** What a heading over shares says; and over percents, where 0.45 may be less than one of a hundred. */
const SHARE = /(?<!\p{L})(?:shares?|proportion|anteil\p{L}*|andel\p{L}*|part (?:de|du|des))(?!\p{L})/iu;
const PERCENT = /%|(?<!\p{L})(?:per ?cent(?:age)?|prozent\p{L}*|prosent\p{L}*|procent\p{L}*|pourcentage|porcentaje|percentuale)(?!\p{L})/iu;
/** Of stocks, held in shares, and not of a whole. */
const STOCK = /(?<!\p{L})(?:price|earnings|dividends?|issued|held|capital|class)(?!\p{L})/iu;
/** Cells of a percent format under the same heading that tell how it is to show. */
const LIKE = 2;

/** A fraction that no one typed as it is: more than four figures past the point. */
const isRaw = (n: number): boolean => Math.abs(n) > 0 && Math.abs(n) < 1 && Math.abs(n * 1e4 - Math.round(n * 1e4)) > 1e-6;
/** A division that nothing makes a percent of. */
const isDivided = ({ formula }: CellModel): boolean => formula !== null && formula.stored.includes("/") && !formula.stored.includes("100");
const stemOf = (heading: string): string => heading.toLowerCase().replace(/[\d.,]+/gu, "#").replace(/\s+/gu, " ").trim();

export interface Under {
  readonly cell: CellModel;
  readonly heading: string;
}
/** The number cells of a sheet with the words that stand over their column in their block of rows. */
export function headed(sheet: SheetModel, isNumber: (c: CellModel) => boolean): Under[] {
  const block = blocksOf(sheet);
  const tops = new Map<string, string>();
  return sheet.cells.rowNumbers().flatMap((row) =>
    sheet.cells.row(row).flatMap((cell): Under[] => {
      if (!isFilled(cell)) return [];
      const key = `${block(row)[0]} ${cell.at.col}`;
      if (cell.input.kind === "text" && cell.formula === null) tops.set(key, cell.input.s.trim());
      const heading = tops.get(key) ?? "";
      return heading === "" || !isNumber(cell) ? [] : [{ cell, heading }];
    }),
  );
}

function rawOn(model: WorkbookModel, sheet: SheetModel, old: SheetModel | undefined, valueOf: (c: CellModel) => number | null): Under[] {
  const all = headed(sheet, (c) => valueOf(c) !== null);
  // A heading stands over hundreds of cells.
  const stems = new Map([...new Set(all.map((u) => u.heading))].map((h) => [h, stemOf(h)] as const));
  const stem = (heading: string): string => stems.get(heading) ?? "";
  const raw = all.filter(({ cell }) => plain(codeOf(model, cell)) && isRaw(valueOf(cell) ?? 0));
  if (raw.length === 0) return [];
  const percents = Map.groupBy(all.filter(({ cell }) => formatKind(codeOf(model, cell)) === "percent"), (u) => stem(u.heading));
  // Fractions as people type them, 0.7: a heading over more of those than of percents has them so by choice.
  const typed = Map.groupBy(all.filter(({ cell }) => plain(codeOf(model, cell)) && !isRaw(valueOf(cell) ?? 0) && Math.abs(valueOf(cell) ?? 0) < 1 && valueOf(cell) !== 0), (u) => stem(u.heading));
  const shownAsPercents = (heading: string): boolean => {
    const as = percents.get(heading)?.length ?? 0;
    return as >= LIKE && as >= (typed.get(heading)?.length ?? 0);
  };
  const was = old === undefined ? null : oldOf(old, sheet);
  const stood = (c: CellModel): boolean => { const then = was?.(c); return then !== undefined && isFilled(then) && plain(codeOf(model, c)) && then.input.kind !== "text"; };
  // Where one of them is more than the whole, they are no fractions of it.
  const whole = new Set(all.filter(({ cell }) => plain(codeOf(model, cell)) && Math.abs(valueOf(cell) ?? 0) > 1).map((u) => u.heading));
  const says = ({ cell, heading }: Under): boolean =>
    shownAsPercents(stem(heading)) || (!STOCK.test(heading) && !whole.has(heading) && (SHARE.test(heading) || (PERCENT.test(heading) && isDivided(cell))));
  return raw.filter((u) => !stood(u.cell) && says(u));
}

export async function rawShares(at: BookLook): Promise<Finding[]> {
  const { was, now } = at;
  const olds = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([a, b]) => [b, a] as const));
  const sheets = now.model.sheets.filter((s) => s.kind === "worksheet");
  const unread = sheets.some((s) => s.cells.rowNumbers().some((r) => s.cells.row(r).some((c) => c.formula !== null && c.cached === null && c.formula.stored.includes("/") && plain(codeOf(now.model, c)))));
  const worked: ReadonlyMap<CellModel, CellValue> = unread ? await workedValues(at) : new Map<CellModel, CellValue>();
  const valueOf = (c: CellModel): number | null => {
    const v = c.formula === null ? c.input : (worked.get(c) ?? c.cached);
    return v?.kind === "number" ? v.n : null;
  };
  return sheets.flatMap((sheet) =>
    [...Map.groupBy(rawOn(now.model, sheet, olds.get(sheet), valueOf), (u) => u.heading)].flatMap(([heading, all]): Finding[] => {
      const [first] = all;
      const n = first === undefined ? null : valueOf(first.cell);
      if (first === undefined || n === null) return [];
      const one = all.length === 1;
      return [
        {
          ...{ key: `raw shares ${sheet.name} ${heading}`, at: cellsOn(sheet.name, all.map((u) => u.cell.at)), rank: 1 as const },
          seen: `${one ? "a share with no number format shows" : "shares with no number format show"} as ${one ? "a bare fraction" : "bare fractions"} under "${heading}": ${Number(n.toPrecision(9))}`,
          fix: `Give ${one ? "it" : "them"} a percent format, 0.0%`,
        },
      ];
    }),
  );
}
