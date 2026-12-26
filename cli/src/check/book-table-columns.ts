// Formulas that read a column of a table by a name that none of its columns has, as a script leaves them that gave the
// column another name, `Sales[Amount]` where it is "Takings" now. What Excel makes of such a file nobody has seen, so
// the line does not say it.
import { cut, type Finding } from "@agentic-office/service/ao/check";
import { escapedName } from "@agentic-office/service/core/formula";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

type Table = SheetModel["tables"][number];

/** Columns of the table named one by one; past this many they are counted. */
const NAMED = 6;
const same = (a: string, b: string): boolean => a.trim().toLowerCase() === b.trim().toLowerCase();

interface Lacking {
  readonly sheet: SheetModel;
  readonly cell: CellModel;
  readonly table: Table;
  readonly column: string;
}

/** The table that a reference names; one that names none is its own table's. */
function tableOf(tables: readonly Table[], name: string | null, { at }: CellModel): Table | undefined {
  if (name !== null) return tables.find((t) => same(t.name, name));
  return tables.find(({ range: r }) => r.sheet === at.sheet && at.row >= r.top && at.row <= r.bottom && at.col >= r.left && at.col <= r.right);
}

function lackingIn(model: WorkbookModel): Lacking[] {
  const tables = model.sheets.flatMap((s) => s.tables);
  if (tables.length === 0) return [];
  return model.sheets.flatMap((sheet) =>
    sheet.cells.rowNumbers().flatMap((r) =>
      sheet.cells.row(r).flatMap((cell) =>
        (cell.formula?.refs ?? []).flatMap((ref) => {
          const table = ref.kind === "structured" ? tableOf(tables, ref.table, cell) : undefined;
          if (ref.kind !== "structured" || table === undefined) return [];
          return [ref.column, ref.toColumn].flatMap((column) => (column === null || table.columns.some((c) => same(c.name, column)) ? [] : [{ sheet, cell, table, column }]));
        }),
      ),
    ),
  );
}
const keyOf = ({ table, column }: Lacking): string => `${table.name}[${column}]`.toLowerCase();

/** What the column is called now: the one in its place, where that name is new; null where the old table had no such column. */
function nameNow(was: WorkbookModel | null, { table, column }: Lacking): string | null {
  const old = was?.sheets.flatMap((s) => s.tables).find((t) => same(t.name, table.name));
  const at = old?.columns.findIndex((c) => same(c.name, column)) ?? -1;
  const now = old === undefined || at < 0 || old.columns.length !== table.columns.length ? undefined : table.columns[at]?.name;
  return now === undefined || old?.columns.some((c) => same(c.name, now)) === true ? null : now;
}

export function tableColumns({ was, now }: BookLook): Finding[] {
  const had = new Set(was === null ? [] : lackingIn(was.model).map(keyOf));
  const found = lackingIn(now.model).filter((l) => !had.has(keyOf(l)));
  return [...Map.groupBy(found, keyOf).values()].flatMap((those): Finding[] => {
    const [first] = those;
    if (first === undefined) return [];
    const { table, column } = first;
    const is = nameNow(was?.model ?? null, first);
    const columns = table.columns.map((c) => `"${cut(c.name, 30)}"`);
    const has = columns.length > NAMED ? `${columns.slice(0, NAMED).join(", ")} and ${columns.length - NAMED} more` : listed(columns);
    const [read, one] = [`${table.name}[${escapedName(column)}]`, new Set(those.map((l) => l.cell)).size === 1];
    const cells = [...Map.groupBy(those, (l) => l.sheet.name)].map(([sheet, on]) => cellsOn(sheet, new Set(on.map((l) => l.cell.at))));
    return [{
      key: `unknown name ${read}`,
      at: cells.join("; "),
      seen: `${one ? "its formula reads" : "their formulas read"} ${read}, and ${is === null ? `the table has no such column (${has})` : `that column is "${cut(is, 30)}" now`}`,
      fix: is === null ? `Name in ${one ? "it" : "them"} the column that is meant` : `Write ${table.name}[${escapedName(is)}] in ${one ? "it" : "them"}`,
      rank: 0,
    }];
  });
}
