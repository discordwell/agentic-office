// Rows that a change put into a list twice, as a script leaves them that ran once more on what it had written, and a new
// sheet that stands there twice, "Summary" and "Summary1". The totals count such rows twice, and each of them looks right.
// Said of a list only where a column of it told its rows apart before, its first one or one of words, and only of rows
// that fill it in: four hires of one kind whose numbers are still to come are four, whether those cells are empty or say
// "TBC". One new row that comes again by itself may be meant, as the fares there and back on one day are.
import { isToCome, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import { rowsListed } from "./book-places.ts";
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

type Again = readonly (readonly [row: number, first: number])[];
/** The rows of a list that say in every cell what one above them says: each with that one. */
function rowsAgain(runs: readonly PutRows[]): Again {
  const [run] = runs;
  if (run === undefined || run.list.length < ROWS) return [];
  const { sheet, list, cols: [left, right] } = run;
  const cols = Array.from({ length: right - left + 1 }, (_, k) => left + k);
  const apart = cols.find((c) => (c === left || list.every((r) => sheet.cells.get(r, c)?.input.kind === "text")) && list.every((r) => isTyped(sheet.cells.get(r, c))) && new Set(list.map((r) => holds(sheet.cells.get(r, c)))).size === list.length);
  if (apart === undefined) return [];
  const others = list.map((r) => holds(sheet.cells.get(r, apart)));
  const waits = (row: number): boolean => {
    const v = sheet.cells.get(row, apart)?.input;
    return v?.kind === "text" && isToCome(v.s, others);
  };
  const put = new Set(runs.flatMap((r) => Array.from({ length: r.last - r.first + 1 }, (_, k) => r.first + k)));
  const first = new Map<string, number>();
  return [...new Set([...list, ...put])].toSorted((a, b) => a - b).flatMap((row) => {
    if (!isTyped(sheet.cells.get(row, apart)) || waits(row) || cols.filter((c) => isTyped(sheet.cells.get(row, c))).length < TYPED) return [];
    const words = cols.map((c) => holds(sheet.cells.get(row, c))).join("|");
    const above = first.get(words);
    if (above === undefined) first.set(words, row);
    return above === undefined ? [] : [[row, above] as const];
  });
}

/** Whether the rows are ones the list had, or new ones that differ and come again in their order: what a second run leaves. */
const isRunTwice = (again: Again, list: readonly number[]): boolean =>
  again.some(([row, first], k) => list.includes(first) || (again[k + 1]?.[0] === row + 1 && again[k + 1]?.[1] === first + 1));

const said = (sheet: SheetModel, again: Again, isSure: boolean): Finding => {
  const one = again.length === 1;
  const rows = rowsListed(again.map(([r]) => r));
  const first = [...new Set(again.map(([, r]) => r))];
  return {
    key: `put twice ${sheet.name} ${again[0]?.[0] ?? 0}`,
    at: `sheet "${sheet.name}", ${rows}`,
    seen: `${one ? "it says" : "they say"} in every cell what ${rowsListed(first)} say${first.length === 1 ? "s" : ""}, in a list no two rows of which were the same`,
    fix: `Take ${rows} out${isSure ? "" : `, unless ${one ? "both" : "all of them"} are meant`}`,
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
      const [again, run] = [rowsAgain(runs), runs[0]];
      return run === undefined || again.length === 0 ? [] : [said(run.sheet, again, isRunTwice(again, run.list))];
    }),
    ...sheetsTwice(look),
  ];
}
