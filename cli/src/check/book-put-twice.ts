// Rows that a change put into a list twice, as a script leaves them that ran once more on what it had written, and a new
// sheet that stands there twice, "Summary" and "Summary1". The totals count such rows twice, and each of them looks right.
// Said of a list only where a column of it told its rows apart before, its first one or one of words, and only of rows
// that fill it in: four hires of one kind whose numbers are still to come are four.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import { listed } from "./book-places.ts";
import { putRows, type PutRows } from "./book-put-rows.ts";
import type { BookLook } from "./parts.ts";

/** Rows of a list by which one of its columns is known to tell them apart. */
const ROWS = 5;
/** Typed cells of a row, and cells of a sheet, fewer of which tell nothing. */
const TYPED = 3;
const CELLS = 8;

/** What a cell holds, a formula by how it reads from where it stands. */
const holds = (c: CellModel | undefined): string => (c === undefined || !isFilled(c) ? "" : c.formula !== null ? `=${c.formula.relative}` : JSON.stringify(c.input));
const isTyped = (c: CellModel | undefined): boolean => c !== undefined && isFilled(c) && c.formula === null;

/** The rows of a list that say in every cell what one above them says: each with that one. */
function rowsAgain(runs: readonly PutRows[]): (readonly [row: number, first: number])[] {
  const [run] = runs;
  if (run === undefined || run.list.length < ROWS) return [];
  const { sheet, list, cols: [left, right] } = run;
  const cols = Array.from({ length: right - left + 1 }, (_, k) => left + k);
  const apart = cols.find((c) => (c === left || list.every((r) => sheet.cells.get(r, c)?.input.kind === "text")) && list.every((r) => isTyped(sheet.cells.get(r, c))) && new Set(list.map((r) => holds(sheet.cells.get(r, c)))).size === list.length);
  if (apart === undefined) return [];
  const put = new Set(runs.flatMap((r) => Array.from({ length: r.last - r.first + 1 }, (_, k) => r.first + k)));
  const first = new Map<string, number>();
  return [...new Set([...list, ...put])].toSorted((a, b) => a - b).flatMap((row) => {
    if (!isTyped(sheet.cells.get(row, apart)) || cols.filter((c) => isTyped(sheet.cells.get(row, c))).length < TYPED) return [];
    const words = cols.map((c) => holds(sheet.cells.get(row, c))).join("|");
    const above = first.get(words);
    if (above === undefined) first.set(words, row);
    return above === undefined ? [] : [[row, above] as const];
  });
}

const rowsSaid = (rows: readonly number[]): string => {
  const runs: [number, number][] = [];
  for (const r of rows) {
    const last = runs.at(-1);
    if (last !== undefined && last[1] === r - 1) last[1] = r;
    else runs.push([r, r]);
  }
  return `row${rows.length === 1 ? "" : "s"} ${listed(runs.map(([a, b]) => (a === b ? `${a}` : `${a} ${b === a + 1 ? "and" : "to"} ${b}`)))}`;
};

const said = (sheet: SheetModel, again: readonly (readonly [number, number])[]): Finding => {
  const one = again.length === 1;
  const rows = rowsSaid(again.map(([r]) => r));
  const first = [...new Set(again.map(([, r]) => r))];
  return {
    key: `put twice ${sheet.name} ${again[0]?.[0] ?? 0}`,
    at: `sheet "${sheet.name}", ${rows}`,
    seen: `${one ? "it says" : "they say"} in every cell what ${rowsSaid(first)} say${first.length === 1 ? "s" : ""}, in a list no two rows of which were the same`,
    fix: `Take ${rows} out`,
    rank: 1,
  };
};

const SECOND = /^(?:[ _-]?\(?[1-9]\)?| ?copy)$/iu;

/** The new sheets of one name, but for a number on its end, that hold the same in every cell. */
function sheetsTwice({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  const had = new Set(sheetsNow(was.model, now.model).values());
  const fresh = now.model.sheets.filter((s) => !had.has(s));
  const cellsOf = (s: SheetModel): string[] => s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter(isFilled).map((c) => `${c.at.row}:${c.at.col}${holds(c)}`));
  return fresh.flatMap((s): Finding[] => {
    const like = fresh.filter((o) => o !== s && s.name.startsWith(o.name) && SECOND.test(s.name.slice(o.name.length)));
    const [first] = like;
    const cells = cellsOf(s);
    if (first === undefined || like.length > 1 || cells.length < CELLS || cells.join("\n") !== cellsOf(first).join("\n")) return [];
    if (fresh.some((o) => o !== s && o !== first && cellsOf(o).join("\n") === cells.join("\n"))) return [];
    return [{ key: `put twice sheet ${s.name}`, at: `sheet "${s.name}"`, seen: `it holds in every cell what the sheet "${first.name}" holds, and is new like it`, fix: "Take it out", rank: 1 }];
  });
}

export function putTwiceInBook(look: BookLook): Finding[] {
  const lists = Map.groupBy(putRows(look), (r) => `${r.sheet.key} ${r.cols.join(" ")} ${r.list.join(" ")}`);
  return [
    ...[...lists.values()].flatMap((runs) => {
      const [again, sheet] = [rowsAgain(runs), runs[0]?.sheet];
      return sheet === undefined || again.length === 0 ? [] : [said(sheet, again)];
    }),
    ...sheetsTwice(look),
  ];
}
