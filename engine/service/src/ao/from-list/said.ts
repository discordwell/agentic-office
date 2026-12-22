// What the receipt says of a list made a sheet: how it was read, and which columns kept their words and why, with the
// setting that has them read another way.
import type { ColumnNote } from "./columns.ts";
import type { ListColumn, ListRead } from "./list.ts";
import type { Separator } from "./rows.ts";

const CUT_AT: Readonly<Record<Separator, string>> = { comma: "commas", semicolon: "semicolons", tab: "tabs", bar: "bars" };
const plural = (n: number, one: string): string => `${n.toLocaleString("en-US")} ${one}${n === 1 ? "" : "s"}`;
const listed = (xs: readonly string[]): string => (xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`);
const SHOWN = 5;

const columnSaid = (c: ListColumn): string => (c.name === null ? `Column ${c.letters}` : `${c.name} (column ${c.letters})`);

/** "sheet "stock", 214 rows under the header in row 1, 6 columns, read as UTF-8 cut at semicolons". */
export function sheetSaid(sheet: string, read: ListRead): string {
  const rows = read.rows.length - (read.header === null ? 0 : read.header + 1);
  const under = read.header === null ? ", with no header" : ` under the header in row ${read.header + 1}`;
  const odd = read.text.odd === null ? "" : ` (it writes "${read.text.odd}")`;
  const cut = read.columns.length > 1 ? ` cut at ${CUT_AT[read.separator]}` : "";
  return `sheet "${sheet}", ${plural(rows, "row")}${under}, ${plural(read.columns.length, "column")}, read as ${read.text.as}${odd}${cut}`;
}

/** The settings that read a list another way, each by what it settles; a line that makes the workbook so. */
export type Again = (setting: string) => string;

const CODE_WHY = {
  zero: (v: string) => `"${v}" would lose its first zeros as a number`,
  long: (v: string) => `"${v}" would show as ${Number(v).toExponential(5).replace("e", "E")} as a number`,
  phone: (v: string) => `"${v}" is a phone number or a code`,
} as const;
const ORDER = { day: "dates day first", month: "dates month first" } as const;

/** "B3, B5 and 4 more". */
const placesSaid = (c: ListColumn, { rows, n }: { readonly rows: readonly number[]; readonly n: number }, at: (row: number) => number): string =>
  n > rows.length ? `${rows.map((r) => `${c.letters}${at(r)}`).join(", ")} and ${n - rows.length} more` : listed(rows.map((r) => `${c.letters}${at(r)}`));

function noteSaid(c: ListColumn, note: ColumnNote, at: (row: number) => number, again: Again): string {
  const name = columnSaid(c);
  switch (note.kind) {
    case "code":
      return `${name} is words: ${CODE_WHY[note.why](note.example)}.`;
    case "days": {
      const head = `${name} is words: ${note.n === 1 ? "a date" : `${note.n.toLocaleString("en-US")} dates`} written as "${note.example}"`;
      if (note.reads.length === 2) return `${head}, which may have the day or the month first. To make them dates: ${again(ORDER.day)}, or with ${ORDER.month}.`;
      if (note.reads.length === 1) return `${head}, and they are all dates only with the ${note.reads[0] ?? "day"} first. To make them dates: ${again(ORDER[note.reads[0] ?? "day"])}.`;
      return `${head}, some of which read only with the day first and some only with the month first.`;
    }
    case "not days":
      return `${name} is words: ${c.letters}${at(note.row)} "${note.example}" is no date in that order, so none was turned.`;
    case "no day":
      return `${name} keeps ${plural(note.n, "value")} written as a date as words, at ${placesSaid(c, note, at)}: ${note.early ? `a workbook's dates begin in 1900, and "${note.example}" is before that` : `"${note.example}" is no day of the calendar`}.`;
    case "zone":
      return `${name} is words: "${note.example}" names a time zone, which a date in a workbook cannot hold.`;
    case "two ways":
      return `${name} keeps ${plural(note.n, "value")} such as "${note.example}" as words, since the file does not tell whether a comma or a point marks the decimals. To make them numbers: ${again("decimal comma")}, or with decimal point.`;
    case "odd":
      return `${name} holds numbers and ${plural(note.n, "value")} that ${note.n === 1 ? "is" : "are"} words, which a sum passes over: ${placesSaid(c, note, at)}.`;
    case "cut short":
      return `${name}, ${c.letters}${at(note.row)}: "${note.example}" was written so by the program that made the list, and its last digits are not in the file.`;
  }
}

/** What to know of a list beside its cells, a line each. */
export function listSaid(read: ListRead, again: Again): string[] {
  const first = (read.header ?? -1) + 2;
  const at = (row: number): number => first + row;
  const formulas = read.rows.flatMap((r, k) => r.flatMap((c, i) => (typeof c?.value === "string" && /^[=]./u.test(c.value) ? [`${read.columns[i]?.letters ?? ""}${k + 1}`] : [])));
  const { rows: uneven, most } = read.uneven;
  const rowsSaid = (rows: readonly number[]): string => `${rows.length === 1 ? "Row" : "Rows"} ${listed(rows.slice(0, SHOWN).map((r) => String(r + 1)))}${rows.length > SHOWN ? ` and ${rows.length - SHOWN} more` : ""}`;
  return [
    ...read.columns.flatMap((c) => c.notes.map((n) => noteSaid(c, n, at, again))),
    ...(formulas.length === 0 ? [] : [`${plural(formulas.length, "value")} beginning with = ${formulas.length === 1 ? "is" : "are"} words, no formula: ${listed(formulas.slice(0, SHOWN))}${formulas.length > SHOWN ? ` and ${formulas.length - SHOWN} more` : ""}.`]),
    ...(uneven.length === 0 ? [] : [`${rowsSaid(uneven)} ${uneven.length === 1 ? "does" : "do"} not have the ${most} values the other rows have: look at ${uneven.length === 1 ? "it" : "them"}, a value with a separator or a line break in it may have no quotes.`]),
    ...(read.unclosed.length === 0 ? [] : [`${rowsSaid(read.unclosed)}: a quote opens there that nothing closes, and was read as part of the value.`]),
  ];
}
