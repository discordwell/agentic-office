// A column that says on which row of another sheet each line stands, one off all the way down: a script counts the rows
// of its table from another start than the sheet does. Whoever goes by it looks at another line's figures.
import type { BookRead, Finding } from "@agentic-office/service/ao/check";
import type { CellModel, SheetModel } from "@agentic-office/service/core/sml";
import { columnLetters } from "@agentic-office/types";
import type { BookLook } from "./parts.ts";

/** A heading over numbers of rows: "Row", "Invoice row", "Zeile", "Ligne". */
const HEADING = /^(?:[\p{L}' ]+ )?(?:rows?|zeilen?|lignes?|fila|riga|rij|rad)(?: (?:no\.?|number|nr\.?|in [\p{L}' ]+|#))?$/iu;
/** Lines from which on numbers that are all as far off are no chance. */
const LEAST = 4;
/** A name that tells one line of a list from the others: a number of an invoice, of a parcel, of a customer. */
const isName = (t: string): boolean => t.length >= 4 && /\d/u.test(t) && !/\s\S+\s\S+\s/u.test(t);

const textOf = (c: CellModel): string => (c.input.kind === "text" && c.formula === null ? c.input.s.trim() : "");
const cellsOf = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => [...s.cells.row(r)]);

/** Where each name stands in a sheet that holds it once, by column and row. */
type Index = ReadonlyMap<string, { readonly col: number; readonly row: number } | null>;
function indexOf(s: SheetModel): Index {
  const at = new Map<string, { readonly col: number; readonly row: number } | null>();
  for (const c of cellsOf(s)) {
    const t = textOf(c);
    if (isName(t)) at.set(t, at.has(t) ? null : c.at);
  }
  return at;
}

interface Line {
  readonly name: string;
  readonly said: number;
  readonly is: number;
  readonly col: number;
}
interface Off {
  readonly sheet: SheetModel;
  readonly head: CellModel;
  readonly other: SheetModel;
  readonly lines: readonly Line[];
  readonly by: number;
}

/** The whole numbers under a heading, down to the first other cell. */
function numbersUnder(s: SheetModel, head: CellModel): { readonly row: number; readonly n: number }[] {
  const out: { readonly row: number; readonly n: number }[] = [];
  for (const row of s.cells.rowNumbers().filter((r) => r > head.at.row)) {
    const c = s.cells.get(row, head.at.col);
    if (c?.input.kind !== "number" || c.formula !== null || !Number.isInteger(c.input.n) || c.input.n < 1) break;
    out.push({ row, n: c.input.n });
  }
  return out;
}

function rowsOffIn({ model }: BookRead): Off[] {
  const heads = model.sheets.flatMap((sheet) => cellsOf(sheet).flatMap((head) => (HEADING.test(textOf(head)) ? [{ sheet, head, under: numbersUnder(sheet, head) }] : []))).filter((h) => h.under.length >= LEAST);
  if (heads.length === 0) return [];
  const indexes = new Map<SheetModel, Index>();
  const indexIn = (s: SheetModel): Index => {
    const known = indexes.get(s) ?? indexOf(s);
    indexes.set(s, known);
    return known;
  };
  return heads.flatMap(({ sheet, head, under }) =>
    model.sheets.filter((o) => o !== sheet).flatMap((other): Off[] => {
      const lines = under.flatMap(({ row, n }): Line[] => {
        const found = [...sheet.cells.row(row)].flatMap((c) => {
          const at = indexIn(other).get(textOf(c));
          return at == null ? [] : [{ name: textOf(c), said: n, is: at.row, col: at.col }];
        });
        return found.slice(0, 1);
      });
      const [first] = lines;
      if (first === undefined || lines.length < LEAST || lines.length < under.length / 2) return [];
      const by = first.said - first.is;
      if (by === 0 || lines.some((l) => l.said - l.is !== by || l.col !== first.col)) return [];
      // Counted from the list's first line, or as in a text file whose first line holds the headings, it is right as well.
      const list = other.cells.rowNumbers().filter((r) => r < Math.min(...lines.map((l) => l.is)) && textOf(other.cells.get(r, first.col) ?? head) !== "").at(-1) ?? 0;
      return by < 0 && Math.abs(-by - list) <= 1 ? [] : [{ sheet, head, other, lines, by }];
    }),
  );
}

export function rowsOff({ was, now }: BookLook): Finding[] {
  const found = rowsOffIn(now);
  if (found.length === 0) return [];
  const had = new Set((was === null ? [] : rowsOffIn(was)).map((o) => `${o.sheet.name} ${textOf(o.head)}`));
  return found.flatMap((o): Finding[] => {
    const [first] = o.lines;
    if (first === undefined || had.has(`${o.sheet.name} ${textOf(o.head)}`)) return [];
    const [n, far] = [o.lines.length, Math.abs(o.by)];
    return [
      {
        key: `rows off ${o.sheet.name} ${textOf(o.head)}`,
        at: `sheet "${o.sheet.name}", column ${columnLetters(o.head.at.col)}`,
        seen: `"${textOf(o.head)}" is ${far} too ${o.by > 0 ? "high" : "low"} on all ${n} lines found in sheet "${o.other.name}": "${first.name}" stands on row ${first.is} there, not ${first.said}`,
        fix: `${o.by > 0 ? `Take ${far} off` : `Add ${far} to`} each, and put right alike any row that a text of the sheet names`,
        rank: 1,
      },
    ];
  });
}
