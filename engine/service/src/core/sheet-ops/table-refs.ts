// A formula's range that is exactly a table's data, or the data rows of some of its columns: the receipt notes the
// structured reference, Expenses[Amount], that keeps reading the table when a row is added to it. A fixed range
// leaves the new row out, and a check built on the same range does not catch it. The write stands.
import type { SheetReceiptNote } from "@agentic-office/contracts";
import type { Tokens } from "../formula/index.ts";
import type { SheetModel, TableModel, WorkbookModel } from "../sml/index.ts";

type TableNote = Extract<SheetReceiptNote, { note: "table_reference" }>;
interface Box {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** A column name inside a structured reference: ', [, ] and # are escaped with '. */
const escaped = (name: string): string => name.replace(/['[\]#]/gu, "'$&");

/** The structured reference that names `b` on table `t`, or null when `b` is not its data, its columns' or the whole. */
function structured(t: TableModel, b: Box): string | null {
  const r = t.range;
  if (b.left < r.left || b.right > r.right) return null;
  const whole = b.left === r.left && b.right === r.right;
  if (whole && b.top === r.top && b.bottom === r.bottom) return `${t.name}[#All]`;
  const first = r.top + (t.header ? 1 : 0);
  const last = r.bottom - (t.totals ? 1 : 0);
  if (b.top !== first || b.bottom !== last) return null;
  if (whole) return t.name;
  const name = (col: number): string => escaped(t.columns[col - r.left]?.name ?? "");
  return b.left === b.right
    ? `${t.name}[${name(b.left)}]`
    : `${t.name}[[${name(b.left)}]:[${name(b.right)}]]`;
}

/** One note per range of the formula a table's structured reference names, at `address`. */
export function tableReferences(
  t: Tokens,
  model: WorkbookModel,
  host: SheetModel,
  address: string,
): TableNote[] {
  const out: TableNote[] = [];
  for (const k of t.list) {
    if (k.kind !== "ref" || k.target.kind !== "area" || k.prefix?.book != null) continue;
    const name = k.prefix?.first?.toLowerCase();
    const sheet =
      name === undefined ? host : model.sheets.find((s) => s.name.toLowerCase() === name);
    const { a, b } = k.target;
    const box: Box = {
      top: Math.min(a.row.n, b.row.n),
      left: Math.min(a.col.n, b.col.n),
      bottom: Math.max(a.row.n, b.row.n),
      right: Math.max(a.col.n, b.col.n),
    };
    for (const table of sheet?.tables ?? []) {
      const use = structured(table, box);
      if (use !== null)
        out.push({
          note: "table_reference",
          at: address,
          cells: 1,
          range: t.text.slice(k.start, k.end),
          use,
        });
    }
  }
  return out;
}

/** The notes with `more` added, one note per range and reference: a later cell counts on the first's. */
export function withTableNotes(notes: SheetReceiptNote[], more: readonly SheetReceiptNote[]): void {
  for (const n of more) {
    const i =
      n.note === "table_reference"
        ? notes.findIndex(
            (x) => x.note === "table_reference" && x.range === n.range && x.use === n.use,
          )
        : -1;
    const held = notes[i];
    if (held?.note === "table_reference") notes[i] = { ...held, cells: held.cells + 1 };
    else notes.push(n);
  }
}
