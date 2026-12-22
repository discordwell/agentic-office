// Formulas, charts and rules that a script left where they were while rows went in or out above them: Excel moves each
// reference with the cells it reads, and a library that writes the file does not. The same words then read other cells,
// and nothing on the sheet shows it.
import { formatA1, type Area, type RangeAt } from "@agentic-office/types";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { RowMap } from "./book-rows.ts";
import { listed, type Finding } from "./things.ts";

/** Cells named one by one; past this many they are counted. */
const NAMED = 3;

export interface Sheets {
  readonly was: WorkbookModel;
  /** Each old sheet still there, with the sheet it is now. */
  readonly now: ReadonlyMap<SheetModel, SheetModel>;
  readonly rows: (s: SheetModel) => RowMap;
  readonly cols: (s: SheetModel) => RowMap;
}
/** The cell of the new sheet that an old one's is, by its row and column. */
export const cellNow = (x: Sheets, s: SheetModel, to: SheetModel, row: number, col: number): CellModel | undefined =>
  to.cells.get(row, x.cols(s).now.get(col) ?? col);

const a1 = (r: Area, sheet: string | null = null): string => formatA1(r, sheet);

/** Where the filled rows an old range read stand now, when the same range no longer holds them; null when it does. */
function movedOut(x: Sheets, on: SheetModel, r: Area): Area | null {
  const { now, moved } = x.rows(on);
  if (!moved || !x.now.has(on)) return null;
  const read = on.cells.rowNumbers().filter((n) => n >= r.top && n <= r.bottom && on.cells.row(n).some((c) => c.at.col >= r.left && c.at.col <= r.right));
  const to = read.flatMap((n) => now.get(n) ?? []);
  const [top, bottom] = [to[0], to.at(-1)];
  if (top === undefined || bottom === undefined || (top >= r.top && bottom <= r.bottom)) return null;
  // The ends of the range were blank rows as often as filled ones: they go as far as the filled ones went.
  const [first = r.top, last = r.bottom] = [read[0], read.at(-1)];
  return { ...r, top: r.top + (now.get(first) ?? first) - first, bottom: r.bottom + (now.get(last) ?? last) - last };
}

interface Stuck {
  readonly cell: CellModel;
  readonly read: Area;
  readonly stands: Area;
  readonly on: string | null;
}

function stuckIn(x: Sheets, s: SheetModel, to: SheetModel): Stuck[] {
  const byKey = new Map(x.was.sheets.map((o) => [o.key, o] as const));
  const { now } = x.rows(s);
  return s.cells.rowNumbers().flatMap((r) =>
    s.cells.row(r).flatMap((c): Stuck[] => {
      const row = now.get(r);
      const cell = c.formula === null || row === undefined ? undefined : cellNow(x, s, to, row, c.at.col);
      if (c.formula === null || cell?.formula?.stored !== c.formula.stored) return [];
      for (const ref of c.formula.refs) {
        if (ref.kind !== "cell" && ref.kind !== "range") continue;
        const on = byKey.get(ref.sheet ?? s.key);
        const stands = on === undefined ? null : movedOut(x, on, ref.range);
        if (on !== undefined && stands !== null) return [{ cell, read: ref.range, stands, on: on === s ? null : on.name }];
      }
      return [];
    }),
  );
}

const cellsSaid = (all: readonly Stuck[]): string => {
  const ats = all.slice(0, NAMED).map(({ cell: { at } }) => a1({ top: at.row, bottom: at.row, left: at.col, right: at.col }));
  return all.length > NAMED ? `${ats.join(", ")} and ${all.length - NAMED} more` : listed(ats);
};

/** The areas a sheet's rules and charts hold, by what each is. */
function areasOf(s: SheetModel): { readonly what: string; readonly at: readonly RangeAt[] }[] {
  return [
    ...s.conditional.map((c) => ({ what: `the colour rule "${c.summary}"`, at: c.at })),
    ...s.validations.map((v) => ({ what: v.type === "list" ? "a drop-down list" : "an input rule", at: v.at })),
    ...(s.merges.length === 0 ? [] : [{ what: "merged cells", at: s.merges }]),
  ];
}

function rulesStuck(x: Sheets, s: SheetModel, to: SheetModel): string[] {
  const now = new Set(areasOf(to).flatMap((a) => a.at.map((r) => `${a.what} ${a1(r)}`)));
  return areasOf(s).flatMap(({ what, at }) => {
    const left = at.flatMap((r) => {
      const stands = now.has(`${what} ${a1(r)}`) ? movedOut(x, s, r) : null;
      return stands === null || now.has(`${what} ${a1(stands)}`) ? [] : [[r, stands] as const];
    });
    const [first] = left;
    if (first === undefined) return [];
    return [`${what} on ${a1(first[0])}, whose rows are ${first[1].top} to ${first[1].bottom} now${left.length > 1 ? `, and ${left.length - 1} more` : ""}`];
  });
}

function chartsStuck(x: Sheets, s: SheetModel, to: SheetModel, read: (ref: string) => { readonly on: SheetModel; readonly area: Area } | null): string[] {
  return s.charts.flatMap((c) => {
    const same = to.charts.find((d) => d.title === c.title && d.series.map((y) => y.values).join() === c.series.map((y) => y.values).join());
    if (same === undefined) return [];
    for (const { values } of c.series) {
      const ref = values === null ? null : read(values);
      const stands = ref === null ? null : movedOut(x, ref.on, ref.area);
      if (ref !== null && stands !== null)
        return [`the chart${c.title === null ? "" : ` "${c.title}"`} draws ${a1(ref.area, ref.on.name)}, whose figures stand in ${a1(stands, ref.on.name)} now`];
    }
    return [];
  });
}

export function shiftedIn(x: Sheets, read: (ref: string) => { readonly on: SheetModel; readonly area: Area } | null): Finding[] {
  return [...x.now].flatMap(([s, to]): Finding[] => {
    const at = `sheet "${to.name}"`;
    const stuck = stuckIn(x, s, to);
    const [first] = stuck;
    const formulas: Finding[] = first === undefined ? [] : [
      {
        key: `shifted formulas ${s.name}`,
        at: `${at}, ${cellsSaid(stuck)}`,
        seen: `${stuck.length === 1 ? "its formula reads" : "their formulas read"} other cells than before: rows moved and \`=${first.cell.formula?.stored ?? ""}\` stayed as it was, while what it read in ${a1(first.read, first.on)} stands in ${a1(first.stands, first.on)} now`,
        fix: `Make ${stuck.length === 1 ? "it read" : "each read"} the cells it read before`,
        rank: 1,
      },
    ];
    const rest = [...rulesStuck(x, s, to), ...chartsStuck(x, s, to, read)];
    return [
      ...formulas,
      ...rest.slice(0, NAMED).map((seen, k): Finding => ({
        ...{ key: `shifted ${s.name} ${seen.split(",")[0] ?? k}`, at, rank: 1 },
        seen: `rows moved and left ${seen}`.replace(/^rows moved and left the chart/u, "rows moved, and the chart"),
        fix: "Move its range with the rows",
      })),
    ];
  });
}
