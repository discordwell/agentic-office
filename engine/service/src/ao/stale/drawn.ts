// A chart that drew a table's column, or its row, and no longer does: a save wrote the table's figures and not the
// chart's, or the chart's alone. Certain, since every value of the series was the table's before.
import { figuresIn } from "./figures.ts";
import type { Place } from "./places.ts";
import { thingOf } from "./table-columns.ts";

export interface Undrawn {
  /** The chart's series, and the table's row that gives another figure than it does. */
  readonly series: Place;
  readonly row: Place;
  /** The first category they differ on, with what each shows, and how many more values of the chart are off. */
  readonly of: string;
  readonly draws: string;
  readonly says: string;
  readonly more: number;
}

const key = (text: string): string => text.toLowerCase().replace(/\s+/gu, " ").trim();
const amount = (cell: string | undefined): number | null => {
  const [f, ...more] = figuresIn(cell ?? "");
  return f === undefined || more.length > 0 ? null : (/^\s*[-−(]/u.test(cell ?? "") ? -1 : 1) * Number(f.n);
};

/** Which of the chart's own words a heading or a label of the table is: the series' name, the value's category or neither. */
type Own = "series" | "category" | null;
interface Cell {
  readonly row: string;
  readonly column: number;
  readonly head: Own;
  readonly label: Own;
}

/** For each value of the series, the table's cell with the same figure: down one column, or along one row. */
function cellsOf(series: Place, rows: readonly Place[]): Cell[] | null {
  const [name = "", ...values] = series.cells ?? [];
  const of = series.drawn ?? [];
  if (values.length < 2 || of.length !== values.length) return null;
  const [head] = rows;
  const all = (cellAt: (k: number) => { row: Place | undefined; column: number }): Cell[] | null => {
    const cells = values.map((v, k) => {
      const { row, column } = cellAt(k);
      const [shown, drawn] = [amount(row?.cells?.[column]), amount(v)];
      if (row === undefined || shown === null || shown !== drawn) return null;
      const own = (text = ""): Own => (key(text) === "" ? null : key(text) === key(name) ? "series" : key(text) === key(of[k] ?? "") ? "category" : null);
      return { row: row.id, column, head: own(head?.cells?.[column]), label: own(row.cells?.[0]) };
    });
    return cells.some((c) => c === null) ? null : cells.flatMap((c) => c ?? []);
  };
  const byLabel = of.map((c) => rows.find((r) => key(r.cells?.[0] ?? "") === key(c)));
  if (byLabel.every((r) => r !== undefined))
    for (let column = 1; column < (head?.cells?.length ?? 0); column++) {
      const down = all((k) => ({ row: byLabel[k], column }));
      if (down !== null) return down;
    }
  const own = rows.find((r) => key(r.cells?.[0] ?? "") === key(name));
  const columns = of.map((c) => (head?.cells ?? []).findIndex((h) => key(h) === key(c)));
  return own === undefined || columns.includes(-1) ? null : all((k) => ({ row: own, column: columns[k] ?? 0 }));
}

/**
 * The cell of the table as it is now that a value of the chart stands for: a quarter on, "Q2" heads the first column and
 * no longer the second. None where the row is of something else now, or its column: "Hire a day" where it gave "Hire".
 */
function cellNow(cell: Cell, words: { readonly series: string; readonly category: string }, same: Place | undefined, rows: readonly Place[], heads: readonly string[]): { readonly row: Place; readonly says: string } | undefined {
  const [head, label] = [cell.head, cell.label].map((own) => (own === null ? null : key(words[own])));
  const labelOf = (p: Place): string => key(p.cells?.[0] ?? "");
  const isSame = label === null || (same !== undefined && labelOf(same).includes(label ?? ""));
  const row = isSame ? same : rows.find((p) => labelOf(p) === label);
  const at = (rows[0]?.cells ?? []).findIndex((h) => key(h) === head);
  const thing = thingOf(rows[0]?.cells?.[cell.column]);
  const isAnother = at === -1 && !heads.some((h) => thingOf(h) === thing);
  return row === undefined || isAnother ? undefined : { row, says: row.cells?.[at === -1 ? cell.column : at] ?? "" };
}

const tablesIn = (places: readonly Place[]): Map<string, Place[]> => Map.groupBy(places.filter((p) => p.cells !== undefined && p.drawn === undefined), (p) => p.table ?? "");

/** Each chart with a series that drew a table's figures before the save and draws others than it now, by its first. */
export function undrawnIn(before: readonly Place[], after: readonly Place[]): Undrawn[] {
  const charts = Map.groupBy(seriesOff(before, after), (u) => u.series.table);
  return [...charts.values()].flatMap(([first, ...rest]) =>
    first === undefined ? [] : [{ ...first, more: first.more + rest.reduce((n, u) => n + 1 + u.more, 0) }],
  );
}

function seriesOff(before: readonly Place[], after: readonly Place[]): Undrawn[] {
  const now = new Map(after.map((p) => [p.id, p]));
  const [tables, tablesNow] = [tablesIn(before), tablesIn(after)];
  return before.flatMap((was): Undrawn[] => {
    const series = was.drawn === undefined ? undefined : now.get(was.id);
    if (series === undefined || series.drawn?.join("\n") !== was.drawn?.join("\n")) return [];
    for (const rows of tables.values()) {
      const cells = cellsOf(was, rows);
      if (cells === null) continue;
      const off = cells.flatMap((c, k) => {
        const [same, category, draws] = [now.get(c.row), series.drawn?.[k] ?? "", series.cells?.[k + 1] ?? ""];
        const cell = cellNow(c, { series: series.cells?.[0] ?? "", category }, same, tablesNow.get(same?.table ?? "") ?? [], rows[0]?.cells ?? []);
        const [a, b] = [amount(cell?.says), amount(draws)];
        return cell === undefined || a === null || b === null || a === b ? [] : [{ ...cell, of: category, draws }];
      });
      const [first] = off;
      return first === undefined ? [] : [{ series, ...first, more: off.length - 1 }];
    }
    return [];
  });
}
