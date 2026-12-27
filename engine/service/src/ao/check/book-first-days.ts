// A number of days, or of a month, that a formula gives and a date's format shows as a day: 12 as "12 Jan 1900", an
// empty cell brought over as "0 Jan 1900", MONTH() under "mmm" as "Jan" in every row.
import type { CellValue } from "@agentic-office/contracts";
import { formatA1, type CellAt } from "@agentic-office/types";
import { shownValue } from "../../core/calc/index.ts";
import { isFilled, valueOf } from "../../core/regions/index.ts";
import { formatKind, type CellModel, type WorkbookModel } from "../../core/sml/index.ts";
import type { Finding } from "./things.ts";

/** The days that Excel counts up to the end of 1909: no document of today is about one of them. */
const FIRST = 3654;

/** `worked`: what formulas without a value come to. */
export function firstDays(model: WorkbookModel, isNew: (c: CellModel) => boolean, cellsOn: (sheet: string, cells: readonly CellAt[]) => string, worked: ReadonlyMap<CellModel, CellValue>): Finding[] {
  const sheets = new Map(model.sheets.map((s) => [s.key, s.cells]));
  /** Whether a cell it reads by itself is empty: `C5+2` is 2 Jan 1900 until C5 has its day. */
  const readsNone = (c: CellModel): boolean =>
    (c.formula?.refs ?? []).some((ref) => {
      if (ref.kind !== "cell") return false;
      const read = sheets.get(ref.sheet ?? c.at.sheet)?.get(ref.range.top, ref.range.left);
      return read === undefined || !isFilled(read);
    });
  return model.sheets.flatMap((s) => {
    if (s.kind !== "worksheet") return [];
    const found = s.cells.rowNumbers().flatMap((r) =>
      s.cells.row(r).flatMap((c) => {
        const code = model.styles.xf(c.xf)?.code ?? "General";
        if (c.formula === null || formatKind(code) !== "date" || !isNew(c)) return [];
        const v = worked.get(c) ?? valueOf(c);
        // A format may show nothing for 0.
        return v?.kind === "number" && v.n >= 0 && v.n < FIRST && Number.isInteger(v.n) && /[\p{L}\d]/u.test(shownValue(model, c, v)) ? [{ c, n: v.n, code, isNone: v.n === 0 || readsNone(c) }] : [];
      }),
    );
    return [...Map.groupBy(found, ({ c, code, isNone }) => `${c.at.col} ${code} ${isNone}`).values()].flatMap((all): Finding[] => {
      const [first] = all;
      if (first === undefined) return [];
      const { c, n, code, isNone } = first;
      const one = formatA1({ top: c.at.row, bottom: c.at.row, left: c.at.col, right: c.at.col }, null);
      const shows = shownValue(model, c, { kind: "number", n });
      return [
        {
          ...{ key: `first days ${s.name} ${c.at.col} ${isNone}`, at: cellsOn(s.name, all.map((x) => x.c.at)), rank: 1 as const },
          seen: isNone ? `the formula comes to ${n}, as ${n === 0 ? "from" : "it reads"} an empty cell, and the date's format shows that as "${shows}" (${one}: \`=${c.formula?.stored ?? ""}\`)` : `the formula comes to ${n}, and the format "${code}" shows that as the day "${shows}" (${one}: \`=${c.formula?.stored ?? ""}\`)`,
          fix: isNone ? 'Have it give "" where the cell it reads is empty' : "Give the cells a number's format, or have the formula give a day",
        },
      ];
    });
  });
}
