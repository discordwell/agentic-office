// A new row of a workbook's list that stands outside the alphabet the list is in, as openpyxl's `append` leaves it.
import { cut, listOrderIn, type Finding } from "@agentic-office/service/ao/check";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { cellsOn } from "./book-places.ts";
import { putRows } from "./book-put-rows.ts";
import type { BookLook } from "./parts.ts";

const textAt = (sheet: SheetModel, row: number, col: number): string | null => {
  const c = sheet.cells.get(row, col);
  return c === undefined || c.formula !== null || c.input.kind !== "text" ? null : c.input.s.trim();
};

/** Whether a column counts the rows on, the new ones too: members by their numbers, who joined in the order of the alphabet by chance. */
const countsOn = (sheet: SheetModel, rows: readonly number[], [left, right]: readonly [number, number]): boolean =>
  Array.from({ length: right - left + 1 }, (_, k) => rows.map((row) => sheet.cells.get(row, left + k)?.input)).some((all) =>
    all.every((v, k) => { const above = all[k - 1]; return v?.kind === "number" && (k === 0 || (above?.kind === "number" && v.n === above.n + 1)); }),
  );

export function listOrderFindings(look: BookLook): Finding[] {
  const all = Map.groupBy(putRows(look), (p) => `${p.sheet.name} ${p.list.join(",")}`);
  return [...all.values()].flatMap((runs): Finding[] => {
    const [one] = runs;
    if (one === undefined || one.where === "under total") return [];
    const fresh = runs.flatMap((r) => Array.from({ length: r.last - r.first + 1 }, (_, k) => r.first + k));
    const rows = [...one.list, ...fresh].toSorted((a, b) => a - b);
    if (countsOn(one.sheet, rows, one.cols)) return [];
    for (let col = one.cols[0]; col <= one.cols[1]; col++) {
      const words = rows.map((row) => textAt(one.sheet, row, col));
      if (words.some((w) => w === null || w === "")) continue;
      const isNew = new Set(fresh);
      const was = rows.flatMap((row, k) => (isNew.has(row) ? [] : [words[k] ?? ""]));
      const off = listOrderIn(was, words as string[]);
      return off.map((o) => ({
        key: `list order ${one.sheet.name} ${o.entry}`,
        at: cellsOn(one.sheet.name, [{ sheet: 0, row: rows[o.at] ?? 0, col } as never]),
        seen: `"${cut(o.entry, 40)}" is put ${o.after === null ? "first" : `after "${cut(o.after, 40)}"`} in a list that was in the order of the alphabet`,
        fix: o.before === null ? "Put it last" : `Put its row before the one of "${cut(o.before, 40)}"`,
        rank: 3,
      }));
    }
    return [];
  });
}
