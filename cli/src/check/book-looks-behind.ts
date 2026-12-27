// What a sort leaves on its row numbers where a script writes the values of the rows anew and not their looks: a rate that
// shows as "£0" in the format of the amount that stood there, and a fill, a red word or a line through one that marks
// another record now. Stripes belong to the row numbers, and so may the look of a list's first or last rows, or of its
// largest: these are left alone.
import { colsNow, cut, rowsNow, sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { isFilled, shownText } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { codeOf } from "./book-columns.ts";
import { cellsOn, rowsListed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** The share of a column's cells up to which a look of theirs marks some of them out. */
const ODD = 1 / 3;
/** Rows of a list from which on one look among them says something. */
const LEAST = 4;

interface Moved {
  readonly old: SheetModel;
  readonly sheet: SheetModel;
  /** Where each record stands that is in both with all it held, by its old row; one that kept its row too. */
  readonly rows: ReadonlyMap<number, number>;
}

const typed = (c: CellModel): string | null => (c.formula !== null || !isFilled(c) ? null : c.input.kind === "text" ? c.input.s : c.input.kind === "number" ? String(c.input.n) : null);

/** The sheets whose records stand in one another's rows. */
function movedIn(was: WorkbookModel, now: WorkbookModel): Moved[] {
  return [...sheetsNow(was, now)].flatMap(([old, sheet]): Moved[] => {
    const map = rowsNow(old, sheet);
    if (map.sorted.size === 0 || colsNow(old, sheet, map).moved) return [];
    const all = [...map.now, ...[...map.sorted].map(([to, from]) => [from, to] as const)];
    const same = all.filter(([from, to]) => {
      const held = old.cells.row(from).flatMap((c) => { const v = typed(c); return v === null ? [] : [{ col: c.at.col, v }]; });
      return held.length > 1 && held.every(({ col, v }) => { const c = sheet.cells.get(to, col); return c !== undefined && typed(c) === v; });
    });
    return [{ old, sheet, rows: new Map(same) }];
  });
}

/** What a line of a list is called: its first words. */
const nameOf = (s: SheetModel, row: number): string => s.cells.row(row).flatMap((c) => (c.input.kind === "text" && /\p{L}/u.test(c.input.s) ? [c.input.s.trim()] : []))[0] ?? `row ${row}`;

/** Figures that show in the format of the record that stood on their row. */
function formatsBehind(was: WorkbookModel, now: WorkbookModel, { old, sheet, rows }: Moved): Finding[] {
  // A column whose figures all have one format now was given it.
  const codes = Map.groupBy([...rows.values()].flatMap((r) => sheet.cells.row(r).filter((c) => c.input.kind === "number")), (c) => c.at.col);
  const isOne = (col: number): boolean => new Set(codes.get(col)?.map((c) => codeOf(now, c))).size === 1;
  const off = [...rows].flatMap(([from, to]) =>
    from === to
      ? []
      : old.cells.row(from).flatMap((c) => {
          const [is, stood] = [sheet.cells.get(to, c.at.col), old.cells.get(to, c.at.col)];
          if (is === undefined || stood === undefined || c.input.kind !== "number" || c.formula !== null || !isFilled(stood)) return [];
          const [had, has] = [codeOf(was, c), codeOf(now, is)];
          if (had === has || has !== codeOf(was, stood) || isOne(c.at.col)) return [];
          const [before, shown] = [shownText(c, was), shownText(is, now)];
          return before.rendered && shown.rendered && before.shown !== shown.shown ? [{ is, name: nameOf(sheet, to), before: before.shown, shown: shown.shown }] : [];
        }),
  ).toSorted((a, b) => a.is.at.row - b.is.at.row || a.is.at.col - b.is.at.col);
  const [first] = off;
  if (first === undefined) return [];
  return [
    {
      key: `looks behind formats ${sheet.name}`,
      at: cellsOn(sheet.name, off.map((o) => o.is.at)),
      seen: `rows changed places and their number formats did not: "${cut(first.name)}" shows "${first.shown}", and showed "${first.before}"`,
      fix: "Give each figure the format it had in its old row (openpyxl: number_format goes with the cell, not with the value)",
      rank: 1,
    },
  ];
}

type Mark = "fill" | "colour" | "line through";
interface Look {
  readonly mark: Mark;
  readonly value: string;
}
function looksOf(model: WorkbookModel, c: CellModel | undefined): readonly Look[] {
  const xf = c === undefined ? null : model.styles.classOf(c.xf);
  if (xf === null || xf === undefined) return [];
  return [
    ...(xf.fill === null ? [] : [{ mark: "fill" as const, value: JSON.stringify(xf.fill) }]),
    ...(xf.font.color === null ? [] : [{ mark: "colour" as const, value: JSON.stringify(xf.font.color) }]),
    ...(xf.font.strike ? [{ mark: "line through" as const, value: "" }] : []),
  ];
}
const has = (looks: readonly Look[], l: Look): boolean => looks.some((x) => x.mark === l.mark && x.value === l.value);

/** Whether the rows are as far from each other all along, as stripes are. */
const isStriped = (rows: readonly number[]): boolean => rows.length > 2 && new Set(rows.slice(1).map((r, k) => r - (rows[k] ?? 0))).size === 1;

/** Whether the rows hold the largest or the smallest figures of a column among `all`. */
function atAnEnd(s: SheetModel, rows: readonly number[], all: readonly number[]): Set<string> {
  const cols = new Set(all.flatMap((r) => s.cells.row(r).flatMap((c) => (c.input.kind === "number" && c.formula === null ? [c.at.col] : []))));
  return new Set(
    [...cols].flatMap((col) => {
      const by = all.flatMap((r) => { const c = s.cells.get(r, col); return c?.input.kind === "number" ? [{ r, n: c.input.n }] : []; }).toSorted((a, b) => a.n - b.n);
      const isIn = (part: typeof by): boolean => part.length === rows.length && part.every(({ r }) => rows.includes(r));
      return [...(isIn(by.slice(0, rows.length)) ? [`${col} smallest`] : []), ...(isIn(by.slice(-rows.length)) ? [`${col} largest`] : [])];
    }),
  );
}

/** Looks that mark some records of a list out and stayed on the row numbers, so that they mark others. */
function marksBehind(was: WorkbookModel, now: WorkbookModel, { old, sheet, rows }: Moved): Finding[] {
  const shifted = [...rows].filter(([from, to]) => from !== to).flat();
  if (shifted.length === 0) return [];
  const [top, bottom] = [Math.min(...shifted), Math.max(...shifted)];
  const list = [...rows.keys()].filter((r) => r >= top && r <= bottom).toSorted((a, b) => a - b);
  if (list.length < LEAST || list.length < bottom - top) return [];
  const cols = new Set(list.flatMap((r) => old.cells.row(r).filter(isFilled).map((c) => c.at.col)));
  const found = new Map<string, { readonly mark: Mark; readonly rows: readonly number[] }>();
  for (const col of cols) {
    const at = new Map<string, { readonly look: Look; readonly rows: number[] }>();
    for (const r of list)
      for (const look of looksOf(was, old.cells.get(r, col))) {
        const key = `${look.mark} ${look.value}`;
        const own = at.get(key) ?? { look, rows: [] };
        own.rows.push(r);
        at.set(key, own);
      }
    for (const { look, rows: marked } of at.values()) {
      if (marked.length > list.length * ODD || isStriped(marked)) continue;
      const isAtEdge = marked.every((r, k) => r === top + k) || marked.every((r, k) => r === bottom - marked.length + 1 + k);
      const stayed = list.every((r) => has(looksOf(now, sheet.cells.get(r, col)), look) === marked.includes(r));
      const isOther = marked.every((r) => { const to = rows.get(r); return to !== undefined && !marked.includes(to); });
      if (isAtEdge || !stayed || !isOther) continue;
      const [before, after] = [atAnEnd(old, marked, list), atAnEnd(sheet, marked, list)];
      if ([...before].some((x) => after.has(x))) continue;
      found.set(`${look.mark} ${marked.join(",")}`, { mark: look.mark, rows: marked });
    }
  }
  const [first] = found.values();
  if (first === undefined) return [];
  const [row = 0, ...more] = first.rows;
  const what = first.mark === "fill" ? "the fill" : first.mark === "colour" ? "the colour of the words" : "the line through the words";
  return [
    {
      key: `looks behind marks ${sheet.name}`,
      at: `sheet "${sheet.name}", ${rowsListed(first.rows)}`,
      seen: `rows changed places and ${what} did not: it was on "${cut(nameOf(old, row))}" and is on "${cut(nameOf(sheet, row))}" now, while "${cut(nameOf(old, row))}" stands in row ${rows.get(row) ?? 0} without it${more.length === 0 ? "" : `, and so on in ${more.length} more`}`,
      fix: "Take the look of each row along to its new place (openpyxl: a cell's _style stays where the value is written over)",
      rank: 1,
    },
  ];
}

export function looksBehind({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  return movedIn(was.model, now.model).flatMap((m) => [...formatsBehind(was.model, now.model, m), ...marksBehind(was.model, now.model, m)]);
}
