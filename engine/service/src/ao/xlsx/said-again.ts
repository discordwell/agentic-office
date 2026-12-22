// What a save wrote in a table that the table holds already, or all but: a new row that says again what a row of the
// table says, its dates apart, and a word that differs from the one its column holds by a hyphen or a space alone,
// which a filter, a lookup and a count each take for another. A table whose own rows repeat but for their dates, as a
// weekly log's do, names no row, and a word its column already holds in both ways is the file's own.
import { textOf } from "../../core/regions/grid.ts";
import { isFilled, kindOf, regionsOf, shownText } from "../../core/regions/index.ts";
import type { CellModel, Region, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, formatA1 } from "@agentic-office/types";
import type { SheetEdit } from "./edits.ts";
import { cellText } from "./text.ts";
import { writtenCells } from "./written-cells.ts";

/** Lines of a kind for a sheet; past them the rest are counted. */
const NAMED = 3;
/** The fewest cells, dates apart, that make a row one of its own to say again. */
const TELLS = 2;

/** The rows of a table: those whose every typed cell the save wrote, and those with none it wrote. */
interface Rows {
  readonly fresh: readonly number[];
  readonly old: readonly number[];
}
/** A table of the saved sheet, its rows' typed cells in its columns. */
interface Table {
  readonly model: WorkbookModel;
  readonly sheet: SheetModel;
  readonly region: Region;
  readonly rows: Rows;
}

function rowsOf(sheet: SheetModel, r: Region, wrote: (row: number, col: number) => boolean): Rows {
  const [fresh, old]: [number[], number[]] = [[], []];
  for (let row = r.data.first; row <= r.data.last; row++) {
    const cells = typedIn(sheet, r, row);
    const n = cells.filter((c) => wrote(row, c.at.col)).length;
    if (cells.length > 0 && n === cells.length) fresh.push(row);
    else if (cells.length > 0 && n === 0) old.push(row);
  }
  return { fresh, old };
}

const typedIn = (sheet: SheetModel, { range }: Region, row: number): CellModel[] =>
  sheet.cells.row(row).filter((c) => isFilled(c) && c.formula === null && c.at.col >= range.left && c.at.col <= range.right);

/** A row's cells but its dates, as one key; null for a row of too little to tell it by. */
function keyOf({ model, sheet, region }: Table, row: number): string | null {
  const cells = typedIn(sheet, region, row).filter((c) => kindOf(c, model.styles) !== "date");
  if (cells.length < TELLS || cells.every((c) => textOf(c) === null)) return null;
  return JSON.stringify(cells.map((c) => [c.at.col, textOf(c) ?? shownText(c, model).shown]));
}

/** Each new row that says again what an old one says, with the old one. */
function rowsAgain(t: Table): [number, number][] {
  const old = new Map<string, number>();
  for (const row of t.rows.old) {
    const key = keyOf(t, row);
    if (key === null) continue;
    // Its own rows repeat but for their dates: a log, whose next row does too.
    if (old.has(key)) return [];
    old.set(key, row);
  }
  return t.rows.fresh.flatMap((row): [number, number][] => {
    const was = old.get(keyOf(t, row) ?? "");
    return was === undefined ? [] : [[row, was]];
  });
}

/** "Papers row 8 says again what row 3 does but for "Heard", 2027-01-29 where row 3 has 2027-01-23: …". */
function rowLine({ model, sheet, region }: Table, [row, was]: readonly [number, number]): string {
  const shown = (r: number, col: number): string => {
    const c = sheet.cells.get(r, col);
    return c === undefined || !isFilled(c) ? "nothing" : cellText(c, model);
  };
  const dates = region.columns.flatMap(({ col, header }) => {
    const cells = [sheet.cells.get(row, col), sheet.cells.get(was, col)];
    const dated = cells.some((c) => c !== undefined && c.formula === null && isFilled(c) && kindOf(c, model.styles) === "date");
    const [now, then] = [shown(row, col), shown(was, col)];
    return dated && now !== then
      ? [`${header === null ? `column ${columnLetters(col)}` : `"${header}"`}, ${now} where row ${was} has ${then}`]
      : [];
  });
  return dates.length === 0
    ? `${sheet.name} row ${row} says again all that row ${was} does: take one of them out if they are the same one`
    : `${sheet.name} row ${row} says again what row ${was} does but for ${dates.join("; ")}: change row ${was} if it is the same one`;
}

const JOINT = /[\s\u2010-\u2015\u2212-]+/gu;
/** A word's key: the same for all that differ by a hyphen or a space alone. */
const jointless = (s: string): string => s.trim().replace(JOINT, "-");

const SIGNS: Readonly<Record<string, string>> = {
  "": "nothing",
  " ": "space",
  "\u00a0": "no-break space (\u00a0)",
  "\u202f": "narrow no-break space (U+202F)",
  "-": "hyphen",
  "\u2010": "hyphen U+2010",
  "\u2011": "no-break hyphen (U+2011)",
  "\u2013": "en dash",
  "\u2014": "em dash",
  "\u2212": "minus sign (U+2212)",
};
const signOf = (joint: string): string =>
  SIGNS[joint] ?? (/^ +$/u.test(joint) ? `${joint.length} spaces` : `"${joint}"`);

/** What the column's word has in place of the written one's, at the first joint where they part. */
function parted(written: string, column: string): string {
  const joints = (s: string): string[] => [/^\s*/u.exec(s)?.[0] ?? "", ...(s.trim().match(JOINT) ?? []), /\s*$/u.exec(s)?.[0] ?? ""];
  const [a, b] = [joints(written), joints(column)];
  const k = a.findIndex((x, i) => x !== b[i]);
  const [mine, theirs] = [a[k] ?? "", b[k] ?? ""];
  const place = k === 0 ? " at its start" : k === a.length - 1 ? " at its end" : "";
  if (theirs === "") return `with no ${signOf(mine)}${place}`;
  const one = signOf(theirs);
  const said = /^\d|^"/u.test(one) ? one : `${/^[aeiou]/u.test(one) ? "an" : "a"} ${one}`;
  return mine === "" ? `with ${said}${place}` : `with ${said} for the ${signOf(mine)}${place}`;
}

/** Each word the save wrote in a column that holds it with another hyphen or space, once. */
function wordLines({ sheet, region }: Table, wrote: (row: number, col: number) => boolean): string[] {
  const out: string[] = [];
  for (let col = region.range.left; col <= region.range.right; col++) {
    const mine = new Map<string, number[]>();
    const theirs = new Map<string, Map<string, number>>();
    for (let row = region.data.first; row <= region.data.last; row++) {
      const c = sheet.cells.get(row, col);
      const word = c === undefined || c.formula !== null ? null : textOf(c);
      if (word === null) continue;
      if (wrote(row, col)) {
        const rows = mine.get(word) ?? [];
        rows.push(row);
        mine.set(word, rows);
      } else {
        const same = theirs.get(jointless(word)) ?? new Map<string, number>();
        theirs.set(jointless(word), same.set(word, (same.get(word) ?? 0) + 1));
      }
    }
    for (const [word, rows] of mine) {
      const same = theirs.get(jointless(word));
      const [most] = [...(same ?? [])].toSorted((a, b) => b[1] - a[1]);
      if (same === undefined || most === undefined || same.has(word)) continue;
      const [row = 0] = rows;
      const at = formatA1({ top: row, left: col, bottom: row, right: col }, null);
      const cells = rows.length === 1 ? at : `${at} and ${rows.length - 1} more`;
      out.push(
        `${sheet.name} ${cells} "${word}": the column has "${most[0]}", in ${most[1]} ${most[1] === 1 ? "cell" : "cells"}, ${parted(word, most[0])}, and a filter lists the two apart: write it as the column does`,
      );
    }
  }
  return out;
}

const few = (lines: readonly string[], sheet: string, what: string): string[] =>
  lines.length <= NAMED ? [...lines] : [...lines.slice(0, NAMED), `${sheet}: ${lines.length - NAMED} more ${what}`];

/** The rows and the words of tables the save wrote that say again what the table held; `named`: a sheet's name now. */
export function saidAgain(
  after: WorkbookModel,
  written: readonly SheetEdit[],
  named: (sheet: string) => string,
): string[] {
  const bySheet = Map.groupBy(
    written.filter((e) => "sheet" in e),
    (e) => ("sheet" in e ? named(e.sheet) : ""),
  );
  return after.sheets.flatMap((sheet) => {
    const cells = writtenCells(bySheet.get(sheet.name) ?? []);
    if (sheet.kind !== "worksheet" || cells.length === 0) return [];
    const at = new Set(cells.map((c) => `${c.row}:${c.col}`));
    const wrote = (row: number, col: number): boolean => at.has(`${row}:${col}`);
    const tables = regionsOf(sheet, after)
      .filter((r) => r.headerRow !== null && r.source !== "form" && cells.some((c) => r.data.first <= c.row && c.row <= r.data.last))
      .map((region): Table => ({ model: after, sheet, region, rows: rowsOf(sheet, region, wrote) }))
      .filter((t) => t.rows.old.length > 0);
    return [
      ...few(tables.flatMap((t) => rowsAgain(t).map((pair) => rowLine(t, pair))), sheet.name, "rows say again what one above them does"),
      ...few(tables.flatMap((t) => wordLines(t, wrote)), sheet.name, "words differ from their column's by a hyphen or a space alone"),
    ];
  });
}
