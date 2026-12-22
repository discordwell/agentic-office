// A table's heading typed over, which renames its column as in Excel: what a value makes of the heading, and what each
// table's columns are named once the batch is through, which its formulas may name. The table's part and the formulas
// that named the column before follow in refs/parts/headings.ts.
import type { RefusalReason } from "@agentic-office/contracts";
import type { CellAt, ValueInput } from "@agentic-office/types";
import { headingOf } from "../refs/parts/headings.ts";
import type { TableModel, WorkbookModel } from "../sml/index.ts";
import { addressAt, type PlanContext } from "./context.ts";
import { tableNamed, type NamedTable } from "./own-table.ts";

/** Excel's own limit: it cuts a longer heading's name. */
const LONGEST = 255;
const fold = (s: string): string => s.toLowerCase();

/** The name a typed value gives a column, "" for nothing; null for a value that is no text: a formula, a date, 5%. */
function nameTyped(v: ValueInput): string | null {
  if (v === null) return "";
  if (typeof v === "number") return String(v);
  if (typeof v === "string") return v.startsWith("=") && v.length > 1 ? null : v.trim();
  return typeof v === "object" && "text" in v ? v.text.trim() : null;
}

/** The heading `sent` writes over `table`'s column at `at`, or why it cannot be one. */
export function headingText(
  ctx: PlanContext,
  table: TableModel,
  at: CellAt,
  sent: ValueInput,
): { readonly kind: "text"; readonly s: string } | RefusalReason {
  const invalid = (path: string, problem: string, expected: string): RefusalReason => ({
    code: "invalid_input",
    issues: [{ path, problem, expected, didYouMean: null }],
  });
  const where = `${addressAt(ctx.model, at)} heads a column of table ${table.name}`;
  const name = nameTyped(sent);
  if (name === null) return invalid("value", `${where} and gives it its name, which is text`, "text");
  if (name === "") return invalid("heading", `${where}, which always has a name`, "write its new one");
  if (name.length > LONGEST)
    return invalid("heading", `${where} and gives it its name, here of ${name.length} characters`, `write ${LONGEST} at most`);
  const k = at.col - table.range.left;
  const names =
    ctx.tablesComing?.get(fold(table.name))?.columns ??
    table.columns.map((c, i) => (i === k ? name : headingOf(c.name)));
  if (names.some((n, i) => i !== k && n !== null && fold(n) === fold(name)))
    return { code: "duplicate_header", table: table.name, header: name, names: names.flatMap((n) => n ?? []) };
  return { kind: "text", s: name };
}

/** The tables whose headings the batch types over, by name, folded, with the names their columns have after it. */
export function reworded(
  model: WorkbookModel,
  typed: (at: CellAt) => ValueInput | undefined,
): Map<string, NamedTable> {
  const out = new Map<string, NamedTable>();
  for (const t of model.sheets.flatMap((s) => s.tables)) {
    if (!t.header) continue;
    const was = new Map<string, string>();
    const columns = t.columns.map((c, i) => {
      const old = headingOf(c.name);
      const sent = typed({ sheet: t.range.sheet, row: t.range.top, col: t.range.left + i });
      const now = sent === undefined ? null : nameTyped(sent);
      if (now === null || now === "" || now === old) return old;
      was.set(fold(old), now);
      return now;
    });
    if (was.size > 0) out.set(fold(t.name), { ...tableNamed(t), columns, was });
  }
  return out;
}
