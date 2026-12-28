// A table's row as the folder writes it, `| {e47mb8} Boat | {pfrhde} 120 |`, by its cells: each edit finds a cell by its
// name, wherever the edits before it have left it.
import { cellText } from "@agentic-office/service/ao/deck";
import { Unmade, wrote, type Claim, type Entry, type Step } from "./entries.ts";
import type { Laid } from "./lines.ts";
import { reworded } from "./reworded.ts";

interface Cell {
  /** Null for one that an edit put in. */
  readonly cell: string | null;
  text: string;
}

export const isRow = (text: string): boolean => /^\s*\|/u.test(text);

/** A cell's text without the spaces round it, but for those of a ` ¶ ` that parts an empty paragraph off at either end. */
const trimmed = (text: string): string => text.trim().replace(/^¶ /u, " ¶ ").replace(/ ¶$/u, " ¶ ");

const parted = (row: string): string[] =>
  row
    .trim()
    .replace(/^\|/u, "")
    .replace(/(?<!\\)\|$/u, "")
    .split(/(?<!\\)\|/u);
/** The texts between a row's bars. */
export const between = (row: string): string[] => parted(row).map(trimmed);

/** The cells of a row as the folder writes it, a space on each side of a bar: any other is the cell's own, and stays. */
const cellsOf = (entry: Entry): Cell[] =>
  parted(entry.text).map((own) => {
    const t = own.replace(/^ /u, "").replace(/ $/u, "");
    const m = /^\{([a-z0-9]+)\} ?/u.exec(t);
    return m === null ? { cell: null, text: t } : { cell: m[1] ?? null, text: t.slice(m[0].length) };
  });

const put = (entry: Entry, l: Laid, cells: readonly Cell[], step: Step): void =>
  wrote(entry, `${l.pad}| ${cells.map((c) => (c.cell === null ? c.text.replace(/^\{/u, "\\{") : `{${c.cell}} ${c.text}`)).join(" | ")} |`, step);

/** The cell `name` among those its row has now. */
function at(cells: readonly Cell[], name: string): number {
  const k = cells.findIndex((c) => c.cell === name);
  if (k < 0) throw new Unmade("line_removed", `Another edit takes the column of the cell ${name} out.`);
  return k;
}

/** Plain words for a cell: a line for each of its paragraphs, those that stay in the look they have. */
export function cellWords(was: string, value: string): string {
  const own = was.split(" ¶ ");
  return value
    .replace(/\r\n?/gu, "\n")
    .split("\n")
    .map((t, k) => cellText(reworded(own[k] ?? "", t)))
    .join(" ¶ ");
}

export function setCell(entry: Entry, l: Laid, name: string, text: string, step: Step, claim: Claim): void {
  const joined = l.cells?.find((c) => c.cell === name)?.joinedTo;
  if (joined !== undefined) throw new Unmade("merged_cells", `The cell ${name} is joined to ${joined}, whose words show in its place: give them to that one.`);
  claim(`${name}:cell`, `cell ${name}`);
  const cells = cellsOf(entry);
  const cell = cells[at(cells, name)];
  if (cell === undefined || cell.text === text) return;
  cell.text = text;
  put(entry, l, cells, step);
}

/** A row's own text: each cell whose words are other ones than the row had; by their words where one came or went. */
export function setRow(entry: Entry, l: Laid, texts: readonly string[], step: Step, claim: Claim): void {
  const own = l.cells ?? [];
  if (own.length === texts.length) return own.forEach((c, k) => void (texts[k] !== trimmed(c.text) && setCell(entry, l, c.cell, texts[k] ?? "", step, claim)));
  if (entry.by !== undefined) throw new Unmade("line_named_twice", `Another edit changes the row ${l.line} already.`);
  let left = [...own];
  const cells = texts.map((text): Cell => {
    const i = left.findIndex((c) => c.text === text);
    const hit = i < 0 ? undefined : left[i];
    if (hit !== undefined) left = left.slice(i + 1);
    return { cell: hit?.cell ?? null, text };
  });
  put(entry, l, cells, step);
}

/** A new cell in each row after the one in `column`, or that one taken out. `rows`: the rows that are still there, each with its text for a new cell. */
export function setColumn(rows: readonly { readonly entry: Entry; readonly l: Laid; readonly text: string | null }[], column: number, step: Step, claim: Claim): void {
  for (const { entry, l, text } of rows) {
    const name = l.cells?.[column]?.cell ?? "";
    const cells = cellsOf(entry);
    if (text === null) {
      claim(`${name}:cell`, `cell ${name}`);
      cells.splice(at(cells, name), 1);
      if (cells.length === 0) throw new Unmade("last_column", `It is the table's last column: \`remove\` the table's own line ${l.under ?? ""} to take the table out.`);
    } else {
      let k = at(cells, name) + 1;
      while (k < cells.length && cells[k]?.cell === null) k++;
      cells.splice(k, 0, { cell: null, text });
    }
    put(entry, l, cells, step);
  }
}

/**
 * A new row beside columns that came or went in the same call: its cells are those of the table as it was given, each
 * goes with its column, and a new column's is empty. `beside`: a row of the table with these columns, as it was.
 */
export function fitRow(entry: Entry, beside: Entry, was: Laid): void {
  const texts = between(entry.text);
  const own = was.cells ?? [];
  if (texts.length !== own.length) return;
  const pad = /^ */u.exec(entry.text)?.[0] ?? "";
  entry.text = `${pad}| ${cellsOf(beside).map((c) => (c.cell === null ? "" : (texts[own.findIndex((x) => x.cell === c.cell)] ?? ""))).join(" | ")} |`;
}
