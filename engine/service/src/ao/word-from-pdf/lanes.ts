// The units of a page that sets its text in columns (core/pdf/read/columns.ts), each with the column it stands in. A
// column's lines are moved to where the first column's stand, as a Word section's columns are one text: an indent, a
// list's place and a line's end are then read alike in each. A unit whose lines run from one column into the next is
// one in each; the last pages of a text in columns, too short to show them, take the columns of its other pages.
import { columnSets, columnsOf, type ColumnItem, type Columns, type ColumnSet, type PageModel, type TextLine } from "../../core/pdf/read/index.ts";
import type { Apart } from "./markers.ts";
import type { RawUnit, Unit } from "./read.ts";
import type { InColumns } from "./types.ts";

/** A set of columns on a page, one for all the units in it. */
export interface Lanes {
  /** How Word sets them; null for columns of different widths or more than three, which are laid as one. */
  readonly look: InColumns | null;
  readonly lefts: readonly number[];
  /** Where the last column ends. */
  readonly right: number;
}

export interface Lane {
  readonly of: Lanes;
  readonly index: number;
}

/** A unit with its column. */
export type LanedUnit = RawUnit & Pick<Unit, "lane" | "among">;

interface Piece extends ColumnItem {
  /** A line, or a table's unit. */
  readonly of: TextLine | RawUnit;
}
interface Found {
  readonly lanes: Lanes;
  readonly columnOf: ReadonlyMap<TextLine | RawUnit, number>;
}
/** A unit, or the part of one in one column. */
interface Part {
  readonly unit: RawUnit;
  readonly lane: Lane | null;
}

const sizeOf = (l: TextLine): number => l.spans[0]?.size ?? 10;

/** The size most of the letters are set in. */
function bodySize(units: readonly RawUnit[]): number {
  const by = new Map<number, number>();
  for (const l of units.flatMap((u) => u.lines)) by.set(sizeOf(l), (by.get(sizeOf(l)) ?? 0) + l.text.length);
  return [...by].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 10;
}

const boxOf = (lines: readonly TextLine[]): TextLine["rect"] => ({
  x0: Math.min(...lines.map((l) => l.rect.x0)),
  top: Math.min(...lines.map((l) => l.rect.top)),
  x1: Math.max(...lines.map((l) => l.rect.x1)),
  bottom: Math.max(...lines.map((l) => l.rect.bottom)),
});

/** A page's lines, and its tables, each one whole. */
const piecesOf = (units: readonly RawUnit[]): Piece[] =>
  units.flatMap((unit): Piece[] =>
    unit.k === "table"
      ? [{ of: unit, rect: boxOf(unit.lines), text: null, size: 0, bold: false }]
      : unit.lines.map((line) => ({ of: line, rect: line.rect, text: line.text, size: sizeOf(line), bold: line.spans.every((s) => s.bold) })),
  );

function foundIn(s: Pick<ColumnSet<Piece>, "columns" | "lefts" | "width" | "gap" | "even">): Found {
  const right = s.even ? (s.lefts.at(-1) ?? 0) + s.width : Math.max(...s.columns.flat().map((p) => p.rect.x1));
  const look = s.even ? { count: s.lefts.length, width: s.width, gap: s.gap } : null;
  return { lanes: { look, lefts: s.lefts, right }, columnOf: new Map(s.columns.flatMap((c, j) => c.map((p) => [p.of, j] as const))) };
}

/** A unit's runs of lines in one column, or across, those of the first column first. */
function partsOf(unit: RawUnit, found: readonly Found[]): Part[] {
  const laneOf = (of: TextLine | RawUnit): Lane | null => {
    const f = found.find((x) => x.columnOf.has(of));
    return f === undefined ? null : { of: f.lanes, index: f.columnOf.get(of) ?? 0 };
  };
  if (unit.k === "table") return [{ unit, lane: laneOf(unit) }];
  const out: { lines: TextLine[]; lane: Lane | null }[] = [];
  for (const line of unit.lines) {
    const lane = laneOf(line);
    const cur = out.at(-1);
    if (cur !== undefined && alongside(cur.lane, lane)) cur.lines.push(line);
    else out.push({ lines: [line], lane });
  }
  const parts = out.map(({ lines, lane }) => ({ unit: { ...unit, lines }, lane }));
  const [first] = parts;
  return parts.every((p) => p.lane !== null && p.lane.of === first?.lane?.of) ? parts.sort(byColumn) : parts;
}

const byColumn = (a: Part, b: Part): number => (a.lane?.index ?? 0) - (b.lane?.index ?? 0);

/**
 * The parts where one the tags put between those of a set's column is in it too, as a heading at a column's foot is that
 * stands over what comes across the page.
 */
function filled(parts: readonly Part[], set: Lanes): Part[] {
  const last = parts.findLastIndex((p) => p.lane?.of === set);
  let lane: Lane | null = null;
  return parts.map((p, k) => {
    if (p.lane?.of === set) lane = p.lane;
    if (lane === null || p.lane !== null || p.unit.tag === null || k > last) return p;
    const from = set.lefts[lane.index] ?? 0;
    const to = set.lefts[lane.index + 1] ?? set.right + 2;
    return p.unit.lines.every((l) => l.rect.x0 >= from - 2 && l.rect.x1 <= to) ? { ...p, lane } : p;
  });
}

/** The parts with a set's in the order its columns are read, or as they were with none in it where the PDF's tags read otherwise. */
function ordered(all: readonly Part[], set: Lanes): Part[] {
  const parts = filled(all, set);
  const isIn = (p: Part): boolean => p.lane?.of === set;
  const own = parts.filter(isIn);
  const from = parts.findIndex(isIn);
  const sorted = [...own].sort(byColumn);
  const as = parts.slice(from, from + own.length).every((p, k) => p === sorted[k]);
  if (!as && own.some((p) => p.unit.tag !== null)) return parts.map((p) => (isIn(p) ? { ...p, lane: null } : p));
  return [...parts.slice(0, from), ...sorted, ...parts.slice(from).filter((p) => !isIn(p))];
}

const movedLine = (l: TextLine, dx: number): TextLine => ({
  ...l,
  rect: { ...l.rect, x0: l.rect.x0 + dx, x1: l.rect.x1 + dx },
  spans: l.spans.map((s) => ({ ...s, rect: { ...s.rect, x0: s.rect.x0 + dx, x1: s.rect.x1 + dx }, xs: s.xs.map((x) => x + dx) })),
});

/** A part with its lines, and the markers drawn beside them, where the first column's stand. A table keeps its place. */
function moved({ unit, lane }: Part): RawUnit {
  const dx = lane === null ? 0 : (lane.of.lefts[0] ?? 0) - (lane.of.lefts[lane.index] ?? 0);
  if (dx === 0 || unit.k === "table") return unit;
  const lines = unit.lines.map((l) => movedLine(l, dx));
  const apart = new Map<TextLine, Apart>();
  unit.lines.forEach((l, k) => {
    const [mark, line] = [unit.apart.get(l), lines[k]];
    if (mark !== undefined && line !== undefined) apart.set(line, { ...mark, x0: mark.x0 + dx, x1: mark.x1 + dx });
  });
  return { ...unit, lines, apart };
}

/** One page's units in their columns. `known`: the document's. */
function pageLaned(units: readonly RawUnit[], page: PageModel, body: number, known: readonly Columns[]): LanedUnit[] {
  const found = columnSets(piecesOf(units), body, known).map(foundIn);
  if (found.length === 0) return units.map((u) => ({ ...u, lane: null, among: page.lines }));
  const parts = found.reduce<Part[]>((ps, f) => ordered(ps, f.lanes), units.flatMap((u) => partsOf(u, found)));
  const inLane = new Set(parts.flatMap((p) => (p.lane === null ? [] : p.unit.lines)));
  const across = page.lines.filter((l) => !inLane.has(l));
  const done = parts.map((p) => ({ unit: moved(p), lane: p.lane }));
  /** The lines of a column, and of those as wide. */
  const beside = (lane: Lane): TextLine[] =>
    done.flatMap((p) => (p.lane?.of === lane.of && (lane.of.look !== null || p.lane.index === lane.index) ? p.unit.lines : []));
  return done.map(({ unit, lane }) => ({ ...unit, lane, among: lane === null ? across : beside(lane) }));
}

/** Every page's units with their columns. */
export function laned(units: readonly RawUnit[], pages: readonly PageModel[]): LanedUnit[] {
  const body = bodySize(units);
  const own = pages.map((_p, k) => units.filter((u) => u.page === k + 1));
  const known = columnsOf(own.map(piecesOf), body);
  return pages.flatMap((page, k) => pageLaned(own[k] ?? [], page, body, known));
}

/** The least words most lines of a text in columns have; a table's cells have fewer. */
const WORDS = 4;

/** Whether most lines of one column stand beside none of another's, as a table's cells do. */
function unlevel(columns: readonly (readonly Piece[])[]): boolean {
  const bases = columns.map((c) => c.flatMap((p) => ("k" in p.of ? p.of.lines : [p.of]).map((l) => l.base)));
  const [least, ...others] = [...bases].sort((a, b) => a.length - b.length);
  const level = (least ?? []).filter((y) => others.some((o) => o.some((z) => Math.abs(y - z) <= 1.5)));
  return (least?.length ?? 0) >= 8 && level.length < 0.5 * (least?.length ?? 0);
}

/** The column each line stands in, a number for each column of the pages, where a page's text is set in columns; the columns of a table are none. */
export function linesInColumns(units: readonly RawUnit[], pages: readonly PageModel[]): ReadonlyMap<TextLine, number> {
  const body = bodySize(units);
  const own = pages.map((_p, k) => piecesOf(units.filter((u) => u.page === k + 1)));
  const known = columnsOf(own, body);
  const sets = own.flatMap((pieces) => columnSets(pieces, body, known));
  const text = sets.filter((s) => {
    const words = s.columns.flat().flatMap((p) => (p.text === null ? [] : [p.text.trim().split(/\s+/u).length]));
    return (words.sort((a, b) => a - b)[Math.floor(words.length / 2)] ?? 0) >= WORDS || unlevel(s.columns);
  });
  const columns = text.flatMap((s) => s.columns);
  return new Map(columns.flatMap((c, j) => c.flatMap((p) => ("k" in p.of ? p.of.lines : [p.of]).map((line) => [line, j] as const))));
}

/** The lowest baseline in each column of a set. */
export function endsOf(units: readonly Unit[], set: Lanes): number[] {
  const bases = (j: number): number[] => units.flatMap((u) => (u.lane?.of === set && u.lane.index === j ? u.lines.map((l) => l.base) : []));
  return set.lefts.map((_x, j) => Math.max(0, ...bases(j)));
}

/** Whether two units on one page stand in one column, or both across it. */
export const alongside = (a: Lane | null, b: Lane | null): boolean => a?.of === b?.of && a?.index === b?.index;
