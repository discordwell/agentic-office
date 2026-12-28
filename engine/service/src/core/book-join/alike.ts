// Whether two things that both sides put in are one: a row, a column, a sheet, each held by all it says.
import { signOf, type SheetDiff } from "../book-pairs/index.ts";
import { FORMULA, rowLines } from "../book-pairs/signs.ts";
import { printWith, tokenizeFormula } from "../formula/index.ts";
import type { CellModel, SheetModel } from "../sml/index.ts";

/**
 * What a formula of a new line says, by the base's rows and columns, so that it is the same word on both sides whatever
 * else went in there. How many rows an area has is left out: the other side may have put one into it. `isKnown`: what is
 * typed on the line says which it is, and it may go on from another row than there, as a balance does.
 */
function formulaSaid(c: CellModel, d: SheetDiff, other: SheetDiff, isKnown: boolean): string {
  const read = tokenizeFormula(c.formula?.stored ?? "");
  if (!read.ok) return c.formula?.stored ?? "";
  const row = (n: number, isOwn: boolean): string => (isOwn && n === c.at.row ? "own" : isOwn && isKnown ? "" : isOwn ? String(d.map.rows.from(n) ?? "new") : "");
  const col = (n: number, isOwn: boolean): string => (isOwn && n === c.at.col ? "own" : String((isOwn ? d.map.cols.from(n) : n) ?? "new"));
  return printWith(read.tokens, ({ prefix, target: t }) => {
    const isOwn = prefix === null;
    // A side may have given the sheet another name.
    const on = isOwn ? "" : `${prefix.book ?? ""}!`;
    if (t.kind === "cell") return `{${on}${row(t.a.row.n, isOwn)},${col(t.a.col.n, isOwn)}}`;
    if (t.kind === "area") {
      // A side may have put a column in at an end of it, or taken the last one out.
      const isOne = (n: number): boolean => { const was = d.map.cols.from(n); return was !== null && other.map.cols.to(was) !== null; };
      let [a, b] = [Math.min(t.a.col.n, t.b.col.n), Math.max(t.a.col.n, t.b.col.n)];
      while (isOwn && a < b && !isOne(a)) a++;
      while (isOwn && b > a && !isOne(b)) b--;
      return `{${on}${col(a, isOwn)}:${col(b, isOwn)}}`;
    }
    if (t.kind === "cols") return `{${on}${col(t.a.n, isOwn)}:${col(t.b.n, isOwn)} whole}`;
    // One side may have given the table another name.
    if (t.kind === "structured") return `{${t.body.toLowerCase()}}`;
    return t.kind === "rows" ? `{${on}rows}` : null;
  });
}

/**
 * What a line that a side put in holds, by the base's rows or columns across it; those that are new, or that the other
 * side took out, say nothing of it.
 */
function saysOf(d: SheetDiff, n: number, isRow: boolean, other: SheetDiff): { readonly at: number; readonly says: string; readonly isFormula: boolean }[] {
  const s = d.now;
  const there = isRow ? other.map.cols : other.map.rows;
  // At the end of a sheet one that is new stands in a blank one's place.
  const news = new Set(isRow ? d.colsAdded : d.rowsAdded);
  const [cells, across] = [isRow ? s.cells.row(n) : s.cells.rowNumbers().flatMap((r) => s.cells.get(r, n) ?? []), isRow ? d.map.cols : d.map.rows];
  const isKnown = cells.filter((c) => signOf(c) !== "" && signOf(c) !== FORMULA).length > 1;
  return (
    cells
      .flatMap((c) => {
        const [at, sign] = [across.from(isRow ? c.at.col : c.at.row), signOf(c)];
        const isFormula = sign === FORMULA;
        return sign === "" || at === null || there.to(at) === null || news.has(isRow ? c.at.col : c.at.row) ? [] : [{ at, says: isFormula ? `=${formulaSaid(c, d, other, isKnown)}` : sign, isFormula }];
      })
      // One side may have dragged its columns.
      .sort((a, b) => a.at - b.at)
  );
}
const word = (says: ReturnType<typeof saysOf>): string => says.map((x) => `${x.at} ${x.says}`).join("\n");

/** What a new line of a side holds. */
export const lineWord = (d: SheetDiff, n: number, isRow: boolean, other: SheetDiff): string => word(saysOf(d, n, isRow, other));
/** The same, where that is enough to know the line by wherever it stands; else "". */
export function tellingWord(d: SheetDiff, n: number, isRow: boolean, other: SheetDiff): string {
  const says = saysOf(d, n, isRow, other);
  return says.filter((x) => !x.isFormula).length > 1 ? word(says) : "";
}

/** Names and numbers that a file gives its parts, which say nothing of what is there. */
const PARTS: ReadonlySet<string> = new Set(["sheet", "part", "drawing", "rid", "id", "name", "key"]);
/** A formula with nothing said of which cells it reads: a row that went in above them leads it on. */
function shapeOf(stored: string): string {
  const read = tokenizeFormula(stored);
  return read.ok ? printWith(read.tokens, ({ target: t }) => (t.kind === "cell" || t.kind === "area" || t.kind === "rows" || t.kind === "cols" ? `{${t.kind}}` : null)) : stored;
}
function sheetWord(s: SheetModel): string {
  const own = [`${s.name}!`, `'${s.name.replaceAll("'", "''")}'!`];
  const bare = (text: string): string => own.reduce((t, x) => t.replaceAll(x, ""), text);
  const cells = s.cells.rowNumbers().flatMap((r) => s.cells.row(r).flatMap((c) => (signOf(c) === "" ? [] : [`${r},${c.at.col} ${c.formula === null ? signOf(c) : shapeOf(c.formula.stored)}`])));
  const { merges, notes, conditional, validations, hyperlinks, autoFilter, frozen, tables, charts } = s;
  return `${cells.join("\n")}\n${bare(JSON.stringify([merges, notes, conditional, validations, hyperlinks, autoFilter, frozen, tables, charts], (key, value: unknown) => (PARTS.has(key) ? undefined : value)))}`;
}
/** Whether two sheets that both sides put in hold the same, whatever they are called. */
export const isOneSheet = (a: SheetModel, b: SheetModel): boolean => rowLines(a).length === rowLines(b).length && sheetWord(a) === sheetWord(b);
