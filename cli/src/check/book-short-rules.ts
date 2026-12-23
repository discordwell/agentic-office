// A colour rule that ended with the formulas of its column, which a change filled on down through rows that stood there
// without them: the rule still ends where they did, so the new ones are never coloured. Rows put under a list are looked
// at by themselves (book-ends-above.ts).
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { formatA1, type Area } from "@agentic-office/types";
import { listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Rows of a rule, and formulas filled on under it, from which on it is a rule for the column. */
const ROWS = 3;

const holds = (a: Area, row: number, col: number): boolean => a.top <= row && a.bottom >= row && a.left <= col && a.right >= col;

/** The last row down to which the change filled on the formula of the rule's last row, in the first of its columns that has one; null for none. */
function filledTo(old: SheetModel, sheet: SheetModel, { top, bottom, left, right }: Area): number | null {
  for (let col = left; col <= right && bottom - top >= ROWS - 1; col++) {
    const form = sheet.cells.get(bottom, col)?.formula?.relative;
    if (form === undefined || old.cells.get(bottom, col)?.formula?.relative !== form) continue;
    let last = bottom;
    while (sheet.cells.get(last + 1, col)?.formula?.relative === form && !isFilledIn(old, last + 1, col) && old.cells.row(last + 1).some(isFilled)) last++;
    if (last - bottom >= ROWS) return last;
  }
  return null;
}
const isFilledIn = (s: SheetModel, row: number, col: number): boolean => {
  const cell = s.cells.get(row, col);
  return cell !== undefined && isFilled(cell);
};

export function shortRules({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  return [...sheetsNow(was.model, now.model)].flatMap(([old, sheet]) => {
    const ends = new Set(old.conditional.flatMap((c) => c.at.map((a) => `${c.summary} ${formatA1(a, null)}`)));
    const short = sheet.conditional.flatMap((c) => {
      const others = sheet.conditional.filter((o) => o.summary === c.summary).flatMap((o) => o.at);
      return c.at.flatMap((at) => {
        const last = ends.has(`${c.summary} ${formatA1(at, null)}`) ? filledTo(old, sheet, at) : null;
        return last === null || others.some((o) => holds(o, last, at.left)) ? [] : [{ at, last }];
      });
    });
    const [first] = short;
    if (first === undefined) return [];
    const all = [...new Map(short.map((s) => [formatA1(s.at, null), formatA1({ ...s.at, bottom: s.last }, null)] as const))];
    const one = all.length === 1;
    return [
      {
        key: `short rules ${sheet.name} ${all.map(([a]) => a).join(" ")}`,
        at: `sheet "${sheet.name}", rows ${first.at.bottom + 1} to ${first.last}`,
        seen: `the formulas run on down there now, and the colour rule${one ? "" : "s"} of ${listed(all.map(([a]) => a))} still end${one ? "s" : ""} where they ended before`,
        fix: `Set ${one ? "the rule" : "the rules"} on ${listed(all.map(([, to]) => to))}`,
        rank: 2,
      },
    ];
  });
}
