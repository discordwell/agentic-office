// sheet.format's `print` as the op's PrintSetup: the rows to repeat, "1" or "1:3", and the columns to repeat, "A" or
// "A:B", on the call's sheet, one page wide, landscape and the other page settings, each kept when not sent.
import type { PrintInput, RefusalReason, SheetReceiptNote } from "@agentic-office/contracts";
import { columnNumber, MAX_COLS, type PrintSetup } from "@agentic-office/types";
import { sheetFor, type CallSheet } from "./names.ts";
import type { SheetView } from "./types.ts";

const bad = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

type Run = PrintSetup["titleRows"];

/** "1", "1:3" or "$1:$3" as rows; null for none. */
function rowsOf(text: string | null): Run | RefusalReason {
  if (text === null) return null;
  const m = /^\s*\$?(\d+)\s*(?:[:-]\s*\$?(\d+))?\s*$/u.exec(text);
  const first = Number(m?.[1] ?? 0);
  const last = Number(m?.[2] ?? m?.[1] ?? 0);
  return m === null || first < 1 || last < first
    ? bad(
        "print.repeatRows",
        `"${text}" is not a row or a run of rows`,
        'rows such as "1" or "1:3", or null for none',
      )
    : { first, last };
}

/** "A", "A:B" or "$A:$B" as columns; null for none. */
function colsOf(text: string | null): Run | RefusalReason {
  if (text === null) return null;
  const m = /^\s*\$?([A-Za-z]{1,3})\s*(?::\s*\$?([A-Za-z]{1,3}))?\s*$/u.exec(text);
  const first = columnNumber((m?.[1] ?? "").toUpperCase());
  const last = columnNumber((m?.[2] ?? m?.[1] ?? "").toUpperCase());
  return m === null || first < 1 || last < first || last > MAX_COLS
    ? bad(
        "print.repeatCols",
        `"${text}" is not a column or a run of columns`,
        'columns such as "A" or "A:B", or null for none',
      )
    : { first, last };
}

export function printOf(
  view: SheetView,
  input: PrintInput,
  call: CallSheet,
  notes: SheetReceiptNote[],
): PrintSetup | RefusalReason {
  if (
    input.repeatRows === undefined &&
    input.repeatCols === undefined &&
    input.fitWidth === undefined &&
    input.landscape === undefined &&
    input.page === undefined
  )
    return bad(
      "print",
      "print names nothing to set",
      "`repeatRows`, `repeatCols`, `fitWidth`, `landscape` or `page`",
    );
  const sheet = sheetFor(view, null, call, notes);
  if (typeof sheet !== "number") return sheet;
  const rows = input.repeatRows === undefined ? undefined : rowsOf(input.repeatRows);
  if (rows !== undefined && rows !== null && "code" in rows) return rows;
  const cols = input.repeatCols === undefined ? undefined : colsOf(input.repeatCols);
  if (cols !== undefined && cols !== null && "code" in cols) return cols;
  return {
    sheet,
    ...(rows === undefined ? {} : { titleRows: rows }),
    ...(cols === undefined ? {} : { titleCols: cols }),
    ...(input.fitWidth === undefined ? {} : { fitWidth: input.fitWidth }),
    ...(input.landscape === undefined ? {} : { landscape: input.landscape }),
    ...(input.page === undefined ? {} : { page: input.page }),
  };
}
