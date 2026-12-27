// What else belongs to the lines of a sheet and stays on its row numbers where a script puts rows in or takes them out:
// a name that formulas read, a table, a link, a note, a hidden or a grouped row or column. Formulas and rules are book-shifted.ts's.
import { columnLetters, formatA1, quoteSheet, type Area } from "@agentic-office/types";
import { shownText } from "../../core/regions/index.ts";
import type { LineProps, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { LineMap } from "./book-rows.ts";
import { movedOut, sameRow, wentOn, type Sheets, type Stands } from "./book-shifted.ts";
import { cut, listed, type Finding } from "./things.ts";

const a1 = (r: Area): string => formatA1(r, null);

/** Ranges named one by one; past this many they are counted. */
const NAMED = 3;

/** What stands for a range by its name, and the words that set that anew. */
interface Named {
  readonly what: "name" | "table";
  readonly name: string;
  readonly at: Area;
  readonly put: (r: Area) => string;
}

/** The names and tables of a sheet that stand for the range they stood for. */
function sameRanges(x: Sheets, s: SheetModel, to: SheetModel, now: WorkbookModel): Named[] {
  const known = new Map(now.names.map((n) => [n.name.toLowerCase(), n.formula] as const));
  const names = x.was.names.flatMap(({ name, builtin, hidden, formula, refs: [ref, ...more] }): Named[] => {
    if (builtin !== null || hidden || more.length > 0 || (ref?.kind !== "range" && ref?.kind !== "cell") || ref.sheet !== s.key || known.get(name.toLowerCase()) !== formula) return [];
    const put = (r: Area): string => `have the name "${name}" stand for ${quoteSheet(to.name)}!${a1(r).replace(/([A-Z]+)(\d+)/gu, "$$$1$$$2")}`;
    return [{ what: "name", name, at: ref.range, put }];
  });
  const tables = s.tables.flatMap((t): Named[] => {
    if (!to.tables.some((o) => o.name === t.name && a1(o.range) === a1(t.range))) return [];
    // The filter of a table leaves its totals row out.
    const filter = (r: Area): string => (!t.header ? "" : t.totals ? `, and its autoFilter.ref ${a1({ ...r, bottom: r.bottom - 1 })}` : ", and its autoFilter.ref the same");
    return [{ what: "table", name: t.name, at: t.range, put: (r) => `make the table "${t.name}" ${a1(r)} (openpyxl: sheet.tables["${t.name}"].ref${filter(r)})` }];
  });
  return [...names, ...tables];
}

/** Those of them whose cells stand elsewhere now, the names in one line and the tables in one. */
function rangesLeft(x: Sheets, s: SheetModel, to: SheetModel, now: WorkbookModel): Finding[] {
  const left = sameRanges(x, s, to, now).flatMap((n) => {
    const stands = movedOut(x, s, n.at, false);
    return stands === null || (n.at.top === n.at.bottom && wentOn(x, s, n.at, stands)) ? [] : [{ ...n, stands }];
  });
  return [...Map.groupBy(left, (n) => n.what)].flatMap(([what, all]): Finding[] => {
    const [first, ...more] = all;
    if (first === undefined) return [];
    const one = first.at.top === first.at.bottom && first.at.left === first.at.right;
    const [stood, is] = [a1(first.at), `whose ${one ? "cell is" : "cells are"} ${a1(first.stands.at)} now`];
    const fix = all.slice(0, NAMED).map((n) => n.put(n.stands.at));
    const rest = all.length - fix.length;
    return [{
      ...{ key: `shifted names ${what} ${all.map((n) => n.name).join(" ")}`, at: `sheet "${to.name}"`, rank: 1 },
      seen: `${first.stands.moved} moved, and ${more.length === 0 ? `the ${what} "${first.name}" still stands for ${stood}, ${is}, so that what uses it reads the wrong ${one ? "one" : "ones"}` : `${all.length} ${what}s still stand for the cells they stood for, so that what uses them reads the wrong ones: "${first.name}" for ${stood}, ${is}`}`,
      fix: `${listed(fix).replace(/^\p{L}/u, (c) => c.toUpperCase())}${rest === 0 ? "" : `, and the other ${rest} in the same way`}`,
    }];
  });
}

/** Where the line of one cell stands now, in a list that was sorted too; null where it stands. */
function cellNow(x: Sheets, s: SheetModel, at: Area): Stands | null {
  const [to = at.top] = [...x.rows(s).sorted].find(([, from]) => from === at.top) ?? [];
  return movedOut(x, s, at) ?? (to === at.top ? null : { at: { ...at, top: to, bottom: to }, moved: "rows" });
}

/** Links that hang on the cell they hung on, while its words stand in another. */
function linksLeft(x: Sheets, now: WorkbookModel, s: SheetModel, to: SheetModel): Finding[] {
  const on = (t: SheetModel, target: string, at: Area): boolean => t.hyperlinks.some((h) => h.target === target && h.at.top <= at.top && h.at.bottom >= at.bottom && h.at.left <= at.left && h.at.right >= at.right);
  const words = (model: WorkbookModel, t: SheetModel, { top, left }: Area): string => {
    const cell = t.cells.get(top, left);
    return cell === undefined ? "" : shownText(cell, model).shown.trim();
  };
  const left = s.hyperlinks.flatMap((h) => {
    const stands = h.at.top === h.at.bottom && h.at.left === h.at.right && on(to, h.target, h.at) ? cellNow(x, s, h.at) : null;
    if (stands === null || on(to, h.target, stands.at)) return [];
    const said = words(x.was, s, h.at);
    return said === "" || said !== words(now, to, stands.at) || said === words(now, to, h.at) ? [] : [{ at: h.at, said, is: stands.at, moved: stands.moved }];
  });
  const [first] = left;
  if (first === undefined) return [];
  const many = left.length > 1;
  return [{
    ...{ key: `shifted links ${s.name}`, at: `sheet "${to.name}"`, rank: 1 },
    seen: `${first.moved} moved and left ${many ? `${left.length} links` : "a link"} where ${many ? "they were" : "it was"}: the one of "${cut(first.said)}" is on ${a1(first.at)}, and these words stand in ${a1(first.is)} now`,
    fix: `Put ${many ? "each link" : "the link"} on the cell of its words (after openpyxl's insert_rows or delete_rows: cell.hyperlink.ref = cell.coordinate for each cell with a link)`,
  }];
}

/** What a line of a list is called: its first words. */
function lineOf(t: SheetModel, row: number): string {
  const [first] = t.cells.row(row).flatMap((c) => (c.input.kind === "text" && /\p{L}/u.test(c.input.s) ? [c.input.s.trim()] : []));
  return first ?? "";
}

/** Notes that hang on the cell they hung on, while the line they were written of stands in another row. */
function notesLeft(x: Sheets, s: SheetModel, to: SheetModel): Finding[] {
  const on = (text: string, row: number, col: number): boolean => to.notes.some((n) => n.text === text && n.at.row === row && n.at.col === col);
  const left = s.notes.flatMap(({ at: { row, col }, text }) => {
    const cell = { top: row, bottom: row, left: col, right: col };
    const stands = text.trim() !== "" && on(text, row, col) ? cellNow(x, s, cell) : null;
    if (stands === null || stands.moved !== "rows" || on(text, stands.at.top, col)) return [];
    const [of, beside] = [lineOf(s, row), lineOf(to, row)];
    return of === "" || beside === "" || of === beside || of !== lineOf(to, stands.at.top) ? [] : [{ text, of, beside, from: a1(cell), is: a1(stands.at) }];
  });
  const [first] = left;
  if (first === undefined) return [];
  const many = left.length > 1;
  return [{
    ...{ key: `shifted notes ${s.name}`, at: `sheet "${to.name}"`, rank: 1 },
    seen: `rows moved and left ${many ? `${left.length} notes` : "a note"} where ${many ? "they were" : "it was"}: "${cut(first.text)}" was written of "${cut(first.of)}" and is on "${cut(first.beside)}" now, in ${first.from}, while its line stands at ${first.is}`,
    fix: `Put ${many ? "each note" : "the note"} on the cell of its own line (openpyxl: set cell.comment on the new cell and None on the old one)`,
  }];
}

/** Runs of lines named; past this many the other lines are counted. */
const RUNS = 5;
const runs = (lines: readonly number[], name: (n: number) => string): string => {
  const out: [number, number][] = [];
  for (const n of lines.toSorted((a, b) => a - b)) {
    const last = out.at(-1);
    if (last !== undefined && last[1] === n - 1) last[1] = n;
    else out.push([n, n]);
  }
  const more = out.slice(RUNS).reduce((n, [a, b]) => n + b - a + 1, 0);
  const said = out.slice(0, RUNS).map(([a, b]) => (a === b ? name(a) : `${name(a)} to ${name(b)}`));
  return more === 0 ? listed(said) : `${said.join(", ")} and ${more} more`;
};

/** How many runs of lines next to each other they make. */
const runCount = (lines: readonly number[]): number => new Set(lines.toSorted((a, b) => a - b).map((n, k) => n - k)).size;

/** Rows, or columns, that stayed hidden by their number, so that what was hidden shows. */
function hiddenLeft(what: "row" | "column", { now, moved }: LineMap, was: ReadonlyMap<number, LineProps>, is: ReadonlyMap<number, LineProps>, isIt: (line: number, to: number) => boolean): Omit<Finding, "at">[] {
  if (!moved) return [];
  const hides = (of: ReadonlyMap<number, LineProps>, line: number): boolean => of.get(line)?.hidden === true;
  const shown = [...now].filter(([line, to]) => line !== to && hides(was, line) && hides(is, line) && !hides(is, to) && isIt(line, to)).map(([, to]) => to);
  if (shown.length === 0) return [];
  const over = [...now].filter(([line, to]) => !hides(was, line) && hides(is, to)).map(([, to]) => to);
  const said = (lines: readonly number[]): string => `${what}${lines.length > 1 ? "s" : ""} ${runs(lines, what === "row" ? String : columnLetters)}`;
  return [{
    ...{ key: `shifted hidden ${what} ${shown.join(" ")}`, rank: 1 },
    seen: `${what}s moved, and which are hidden went by number: what was hidden shows now in ${said(shown)}${over.length === 0 ? "" : `, and ${said(over)}, which showed, ${over.length > 1 ? "are" : "is"} hidden`}`,
    fix: `Hide ${said(shown)}${over.length === 0 ? "" : ` and show ${said(over)}`}`,
  }];
}

/** Rows, or columns, whose groups went by their number: some left their group as they moved, and others are in it. */
function groupsLeft(what: "row" | "column", { now, moved }: LineMap, was: ReadonlyMap<number, LineProps>, is: ReadonlyMap<number, LineProps>): Omit<Finding, "at">[] {
  if (!moved) return [];
  const level = (of: ReadonlyMap<number, LineProps>, line: number): number => of.get(line)?.outline ?? 0;
  const pairs = [...now];
  // Every line still has the level it had by its number: whoever set the groups anew gave another.
  if (pairs.some(([line]) => level(was, line) !== level(is, line))) return [];
  const off = pairs.filter(([line, to]) => level(was, line) !== level(is, to));
  const [out, into] = [off.filter(([line]) => level(was, line) > 0), off.filter(([line]) => level(was, line) === 0)].map((l) => l.map(([, to]) => to));
  if (out === undefined || into === undefined || out.length === 0) return [];
  const said = (lines: readonly number[]): string => `${what}${lines.length > 1 ? "s" : ""} ${runs(lines, what === "row" ? String : columnLetters)}`;
  const grouped = pairs.filter(([line]) => level(was, line) > 0).map(([line, to]) => ({ level: level(was, line), to }));
  const by = `openpyxl: sheet.${what}_dimensions[...].outlineLevel`;
  // Of an outline of many groups, or of groups in groups, the lines alone would fill a page.
  const isDeep = grouped.some((g) => g.level > 1) || runCount(grouped.map((g) => g.to)) > RUNS;
  const [are, theirs] = out.length > 1 ? ["are", "their"] : ["is", "its"];
  return [{
    ...{ key: `shifted groups ${what} ${out.join(" ")}`, rank: 1 },
    seen: `${what}s moved, and their groups went by number: ${isDeep ? `${off.length} ${what}s have the group of another` : `${said(out)} ${are} out of ${theirs} group${into.length === 0 ? "" : `, and ${said(into)}, which ${into.length > 1 ? "were" : "was"} not, ${into.length > 1 ? "are" : "is"} in one`}`}`,
    fix: isDeep
      ? `Give each ${what} the level it had before it moved, and the new ones that of the ${what}s they belong to (${by})`
      : `Group ${said(grouped.map((g) => g.to))}, with the new ones that belong there${into.length === 0 ? "" : `, and take ${said(into)} out`} (${by} = 1)`,
  }];
}

export function leftMarks(x: Sheets, now: WorkbookModel): Finding[] {
  return [...x.now].flatMap(([s, to]): Finding[] => {
    const [rows, cols] = [x.rows(s), x.cols(s)];
    const lines = [
      ...(rows.resorted ? [] : hiddenLeft("row", rows, s.rows, to.rows, (r, is) => sameRow(x, s, to, r, is))),
      ...hiddenLeft("column", cols, s.cols, to.cols, () => true),
      ...(rows.resorted ? [] : groupsLeft("row", rows, s.rows, to.rows)),
      ...groupsLeft("column", cols, s.cols, to.cols),
    ];
    return [...rangesLeft(x, s, to, now), ...linksLeft(x, now, s, to), ...notesLeft(x, s, to), ...lines.map((f) => ({ ...f, at: `sheet "${to.name}"` }))];
  });
}
