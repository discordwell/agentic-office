// Whether a line a save could not write was to stand in for rows the save takes out of a sheet, so that taking them out
// would lose what the agent's file still holds: the save writes the sheet's rows anew (the label and half the cells of
// a row that stays say something else), puts a new row where rows go out, or the line holds a row that goes out,
// moved. A row taken out beside a line refused for a reason of its own goes, as the agent asked.
import { headedLefts, listsBeside, parseSheet, same, type Parsed, type SheetLayout } from "@agentic-office/service/ao/xlsx";

/** The rows and columns a save takes out of a sheet, as laid out. */
export interface Lost {
  readonly rows: ReadonlySet<number>;
  readonly cols: ReadonlySet<number>;
}

/** A sheet's filled cells as its file shows them: each row's texts by column. */
type Shown = ReadonlyMap<number, ReadonlyMap<number, string>>;

type Line =
  | { readonly kind: "cell"; readonly row: number; readonly col: number; readonly text: string }
  | { readonly kind: "row"; readonly row: number; readonly left: number; readonly cells: readonly string[] };

function shown(lines: readonly Line[]): Shown {
  const out = new Map<number, Map<number, string>>();
  const put = (row: number, col: number, text: string): void => {
    if (text !== "") out.set(row, (out.get(row) ?? new Map<number, string>()).set(col, text));
  };
  for (const l of lines)
    if (l.kind === "cell") put(l.row, l.col, l.text);
    else l.cells.forEach((text, k) => put(l.row, l.left + k, text));
  return out;
}

const laidOut = (base: SheetLayout): Shown =>
  shown([...base.entries.values()].flatMap((e) => (e.kind === "cell" || e.kind === "row" ? [e] : [])));

function written(parsed: readonly Parsed[], base: SheetLayout): Shown {
  const lefts = headedLefts(parsed);
  const left = (row: number): number => {
    const e = base.entries.get(`row ${row}`);
    return lefts.get(row) ?? (e?.kind === "row" ? e.left : 1);
  };
  return shown(
    parsed.flatMap((p): Line[] =>
      p.kind === "cell" ? [p] : p.kind === "row" ? [{ ...p, left: left(p.row) }] : [],
    ),
  );
}

/** Whether the first of `mine` and at least half of them pass `test`. */
const most = <T>(mine: readonly T[], test: (t: T) => boolean): boolean =>
  mine[0] !== undefined && test(mine[0]) && 2 * mine.filter(test).length >= mine.length;

/** Whether rows that stay are written anew, two cells or more of them in all: a title changed is none. */
function writtenAnew(was: Shown, now: Shown, lost: Lost): boolean {
  let cells = 0;
  for (const [row, old] of was) {
    const has = now.get(row);
    if (has === undefined || lost.rows.has(row)) continue;
    if (most([...old], ([col, text]) => !same(has.get(col) ?? "", text))) cells += old.size;
  }
  return cells > 1;
}

/** Whether a new row or column goes in where rows or columns go out. */
function inPlace(parsed: readonly Parsed[], lost: Lost): boolean {
  const beside = (gone: ReadonlySet<number>, after: number): boolean => gone.has(after) || gone.has(after + 1);
  let above = 0;
  for (const p of parsed) {
    if (p.kind === "cell" || p.kind === "row") above = p.row;
    if (p.kind === "new_row" && beside(lost.rows, above)) return true;
    if (p.kind === "structure" && p.op.verb === "insert" && beside(lost[p.op.axis], p.op.after)) return true;
  }
  return false;
}

/** The texts of a line's cells. */
const textsOf = (p: Parsed): readonly string[] =>
  p.kind === "row" || p.kind === "new_row" ? p.cells : p.kind === "cell" ? [p.text] : [];

/**
 * Whether one of the lines not written, `own` those of the sheet's file and `all` those of every sheet's, was to stand
 * in for what the save takes out of the sheet. `text` is the sheet's file as the agent left it.
 */
export function standsFor(
  base: SheetLayout,
  text: string,
  lost: Lost,
  own: readonly Parsed[],
  all: readonly Parsed[],
): boolean {
  const [was, { parsed }] = [laidOut(base), listsBeside(parseSheet(text), base)];
  if (own.length > 0 && (writtenAnew(was, written(parsed, base), lost) || inPlace(parsed, lost))) return true;
  return [...lost.rows].some((row) => {
    const old = [...(was.get(row)?.values() ?? [])];
    return old.length > 1 && all.some((p) => most(old, (t) => textsOf(p).some((x) => same(x, t))));
  });
}
