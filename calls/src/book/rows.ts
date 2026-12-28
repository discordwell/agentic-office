// A list of a workbook as data: its rows by their headings, those that hold what is asked for, with no line laid out and
// no formula worked out for them.
import type { Refusal } from "../types.ts";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import { addressOf, isPlace, placeOf } from "./address.ts";
import { valueIn } from "./cells.ts";
import { ofCell, ofGiven } from "./doubles.ts";
import { listChosen, listsOf, type List } from "./lists.ts";
import type { BookListRow, CellValue } from "./types.ts";

export interface RowsAsked {
  readonly list: string;
  readonly where?: Readonly<Record<string, unknown>> | undefined;
  readonly from?: number | undefined;
  readonly count?: number | undefined;
}
export interface RowsFound {
  readonly list: List;
  readonly rows: readonly BookListRow[];
  readonly found: number;
}

const refuse = (code: string, said: string): Refusal => ({ edit: null, code, said });
const isCount = (n: unknown): boolean => n === undefined || (typeof n === "number" && Number.isInteger(n) && n >= 0);

export function rowsOf(model: WorkbookModel, { list: name, where, from = 0, count = Infinity }: RowsAsked): RowsFound | Refusal {
  if (typeof name !== "string") return refuse("list_unknown", "`list` is an Excel table's name, a sheet that holds one list, or an address in a list.");
  if (!isCount(from) || !(count === Infinity || isCount(count))) return refuse("rows_unread", "`from` and `count` are whole numbers, `from` counted from 0.");
  const all = model.sheets.flatMap((s) => listsOf(model, s));
  const table = all.find((l) => l.table?.toLowerCase() === name.trim().toLowerCase());
  const place = table === undefined ? placeOf(model, name) : null;
  if (place !== null && !isPlace(place)) return { edit: null, ...place };
  const list = table ?? (place === null ? undefined : listChosen(all, name, place));
  if (list === undefined || "code" in list) return refuse(list?.code ?? "list_unknown", list?.said ?? `${name} is no list.`);
  const { at, first, last, left, headings } = list;
  const texts = headings.map((h) => h.text.trim());
  const keys = texts.map((t, k) => (t === "" || texts.indexOf(t) !== texts.lastIndexOf(t) ? columnLetters(left + k) : t));
  const asked: (readonly [number, readonly string[]])[] = [];
  for (const [heading, wanted] of Object.entries(where ?? {})) {
    const k = [keys.indexOf(heading), keys.findIndex((x) => x.toLowerCase() === heading.trim().toLowerCase())].find((n) => n >= 0);
    if (k === undefined) return refuse("heading_unknown", `No column of the list is headed "${heading}": its headings are ${keys.join(", ")}.`);
    asked.push([left + k, (Array.isArray(wanted) ? wanted : [wanted]).map((v) => ofGiven(typeof v === "string" ? { text: v } : v, model.date1904))]);
  }
  const rows: BookListRow[] = [];
  let found = 0;
  for (let row = first; row <= last; row++) {
    if (!asked.every(([col, wanted]) => wanted.includes(ofCell(at.cells.get(row, col))))) continue;
    if (found >= from && rows.length < count) {
      const values: Record<string, CellValue> = Object.fromEntries(keys.map((key, k) => [key, valueIn(at.cells.get(row, left + k), model)]));
      rows.push({ line: addressOf(at.name, `${row}:${row}`), row, values });
    }
    found++;
  }
  return { list, rows, found };
}
