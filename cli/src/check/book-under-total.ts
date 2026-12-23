// Rows like a list's own that a change put under the list's total, which does not count them: a script that writes on
// the first free row of a sheet puts them there. Rows that a formula reads, as a second list with a total of its own,
// have their place.
import type { Finding } from "@agentic-office/service/ao/check";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { putRows, rowsSaid, type PutRows } from "./book-put-rows.ts";
import type { BookLook } from "./parts.ts";

/** Whether a formula outside the rows reads one of them. */
const isRead = (model: WorkbookModel, { sheet, first, last }: PutRows): boolean =>
  model.sheets.some((s) =>
    s.cells.rowNumbers().some((n) =>
      (s !== sheet || n < first || n > last) &&
      s.cells.row(n).some((c) => c.formula?.refs.some((r) => (r.kind === "cell" || r.kind === "range") && (r.sheet ?? s.key) === sheet.key && r.range.top <= last && r.range.bottom >= first) === true),
    ),
  );

/** Whether one of the rows reads the total or the list over it, as a rest or a share of it does. */
const readsList = ({ sheet, first, last }: PutRows): boolean =>
  Array.from({ length: last - first + 1 }, (_, k) => first + k).some((n) =>
    sheet.cells.row(n).some((c) => c.formula?.refs.some((r) => (r.kind === "cell" || r.kind === "range") && r.sheet === null && r.range.top < first && r.range.bottom > 1 && !r.absolute[0]) === true),
  );

export function underTotal(look: BookLook): Finding[] {
  const { model } = look.now;
  return putRows(look).flatMap((rows): Finding[] => {
    if (rows.where !== "under total" || isRead(model, rows) || readsList(rows)) return [];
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
