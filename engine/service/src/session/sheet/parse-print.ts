// sheet.format's `print` as the op's PrintSetup: the rows to repeat, "1" or "1:3", on the call's sheet, one page wide
// and landscape, each kept when not sent.
import type { PrintInput, RefusalReason, SheetReceiptNote } from "@agentic-office/contracts";
import type { PrintSetup } from "@agentic-office/types";
import { sheetFor, type CallSheet } from "./names.ts";
import type { SheetView } from "./types.ts";

const bad = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** "1", "1:3" or "$1:$3" as rows; null for none. */
function rowsOf(text: string | null): PrintSetup["titleRows"] | RefusalReason {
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

export function printOf(
  view: SheetView,
  input: PrintInput,
  call: CallSheet,
  notes: SheetReceiptNote[],
): PrintSetup | RefusalReason {
  if (
    input.repeatRows === undefined &&
    input.fitWidth === undefined &&
    input.landscape === undefined
  )
    return bad("print", "print names nothing to set", "`repeatRows`, `fitWidth` or `landscape`");
  const sheet = sheetFor(view, null, call, notes);
  if (typeof sheet !== "number") return sheet;
  const rows = input.repeatRows === undefined ? undefined : rowsOf(input.repeatRows);
  if (rows !== undefined && rows !== null && "code" in rows) return rows;
  return {
    sheet,
    ...(rows === undefined ? {} : { titleRows: rows }),
    ...(input.fitWidth === undefined ? {} : { fitWidth: input.fitWidth }),
    ...(input.landscape === undefined ? {} : { landscape: input.landscape }),
  };
}
