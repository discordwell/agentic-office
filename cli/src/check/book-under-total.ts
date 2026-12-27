// Rows like a list's own that a change put under the list's total, which does not count them: a script that writes on
// the first free row of a sheet puts them there. Rows that a formula reads, as a second list with a total of its own,
// have their place; and so has a row under a total that is not the list's own sum, as that of a whole of which the list
// shows the largest parts.
import { standAside, type Finding } from "@agentic-office/service/ao/check";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { putRows, rowsSaid, type PutRows } from "./book-put-rows.ts";
import type { BookLook } from "./parts.ts";

/** Whether a formula outside the rows reads one of them. */
export const isRead = (model: WorkbookModel, { sheet, first, last }: Pick<PutRows, "sheet" | "first" | "last">): boolean =>
  model.sheets.some((s) =>
    s.cells.rowNumbers().some((n) =>
      (s !== sheet || n < first || n > last) &&
      s.cells.row(n).some((c) => c.formula?.refs.some((r) => (r.kind === "cell" || r.kind === "range") && (r.sheet ?? s.key) === sheet.key && r.range.top <= last && r.range.bottom >= first) === true),
    ),
  );

/** Whether one of the rows reads the total or the list over it, as a rest or a share of it does. */
export const readsList = ({ sheet, first, last }: Pick<PutRows, "sheet" | "first" | "last">): boolean =>
  Array.from({ length: last - first + 1 }, (_, k) => first + k).some((n) =>
    sheet.cells.row(n).some((c) => c.formula?.refs.some((r) => (r.kind === "cell" || r.kind === "range") && r.sheet === null && r.range.top < first && r.range.bottom > 1 && !r.absolute[0]) === true),
  );

/** A typed total is the sum of its rows where it is that near to it, as shares and rounded figures add up. */
const NEAR = 0.005;
/** Whether the row over them is the sum of the list: a formula that reads its rows, or a figure they add up to. */
function sumsList({ sheet, first, list, cols: [left, right] }: PutRows): boolean {
  return sheet.cells.row(first - 1).some((c) => {
    if (c.at.col < left || c.at.col > right) return false;
    if (c.formula !== null) return c.formula.refs.some((r) => (r.kind === "cell" || r.kind === "range") && r.sheet === null && list.some((n) => r.range.top <= n && r.range.bottom >= n));
    if (c.input.kind !== "number") return false;
    const over = list.flatMap((n) => sheet.cells.get(n, c.at.col) ?? []).flatMap((x) => (x.input.kind === "number" ? [x.input.n] : x.cached?.kind === "number" ? [x.cached.n] : []));
    const sum = over.reduce((a, b) => a + b, 0);
    return over.length > 1 && Math.abs(sum - c.input.n) <= Math.abs(sum) * NEAR;
  });
}

export function underTotal(look: BookLook): Finding[] {
  const { model } = look.now;
  return putRows(look).flatMap((rows): Finding[] => {
    if (rows.where !== "under total" || isRead(model, rows) || readsList(rows) || !sumsList(rows)) return [];
    if (standAside(rows.sheet, Array.from({ length: rows.last - rows.first + 1 }, (_, k) => rows.first + k), rows.list)) return [];
    const one = rows.first === rows.last;
    return [{
      key: `undertotal ${rows.sheet.name} ${rows.first}`,
      at: `sheet "${rows.sheet.name}", ${rowsSaid(rows)}`,
      seen: `${one ? "a row" : "rows"} like the list's own under its total in row ${rows.first - 1}, which does not count ${one ? "it" : "them"}`,
      fix: `Put ${one ? "it" : "them"} above the total and have it count ${one ? "it" : "them"}, or say in your reply why ${one ? "it stands" : "they stand"} under it`,
      rank: 1,
    }];
  });
}
