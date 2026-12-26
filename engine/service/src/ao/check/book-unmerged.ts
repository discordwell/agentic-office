// Merged cells that are merged no more since a change, with their words in the first cell alone: a title that stood over
// its table, "Spring" over two columns, a note over several rows. openpyxl writes into no cell that a merged range
// covers, so a script takes the ranges apart to write, and forgets to put them back.
import { formatA1, type Area } from "@agentic-office/types";
import { isFilled, shownText } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { LineMap } from "./book-rows.ts";
import type { Sheets } from "./book-shifted.ts";
import { cut, listed, type Finding } from "./things.ts";

/** Ranges named one by one; past this many they are counted. */
const NAMED = 3;

interface Apart {
  readonly range: string;
  readonly cell: CellModel;
}

const a1 = (r: Area): string => formatA1(r, null);
const meet = (a: Area, b: Area): boolean => a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;
/** The rows or columns that a merged range covers now; null where its first went, or its last with what it held. */
function spanNow(m: LineMap, [first, last]: readonly [number, number], isEmpty: (at: number) => boolean): readonly [number, number] | null {
  if (!m.moved) return [first, last];
  const from = m.now.get(first);
  const to = m.now.get(last) ?? (from !== undefined && isEmpty(last) ? from + last - first : undefined);
  return from === undefined || to === undefined ? null : [from, to];
}

/** Where a merged range is now; null where some of it went. */
function areaNow(x: Sheets, s: SheetModel, r: Area): Area | null {
  const rows = spanNow(x.rows(s), [r.top, r.bottom], (at) => !s.cells.row(at).some(isFilled));
  const cols = spanNow(x.cols(s), [r.left, r.right], (at) => !s.cells.rowNumbers().some((n) => { const c = s.cells.get(n, at); return c !== undefined && isFilled(c); }));
  return rows === null || cols === null ? null : { top: rows[0], bottom: rows[1], left: cols[0], right: cols[1] };
}

function apartIn(x: Sheets, was: SheetModel, now: SheetModel, model: WorkbookModel): Apart[] {
  return was.merges.toSorted((a, b) => a.top - b.top || a.left - b.left).flatMap((r): Apart[] => {
    if (!isFilled(was.cells.get(r.top, r.left))) return [];
    const area = areaNow(x, was, r);
    if (area === null || (area.top === area.bottom && area.left === area.right) || now.merges.some((m) => meet(m, area))) return [];
    // One that stayed on its numbers while its cells moved is another finding.
    if (a1(area) !== a1(r) && now.merges.some((m) => a1(m) === a1(r))) return [];
    const cell = now.cells.get(area.top, area.left);
    if (cell === undefined || shownText(cell, model).shown === "") return [];
    // Whoever wrote into the cells it covered wanted them apart.
    const under = now.cells.rowNumbers().filter((n) => n >= area.top && n <= area.bottom).flatMap((n) => now.cells.row(n)).some((c) => c !== cell && c.at.col >= area.left && c.at.col <= area.right && isFilled(c));
    return under ? [] : [{ range: a1(area), cell }];
  });
}

export const unmerged = (x: Sheets, model: WorkbookModel): Finding[] =>
  [...x.now].flatMap(([was, now]): Finding[] => {
    const all = was.merges.length === 0 ? [] : apartIn(x, was, now, model);
    const [first] = all;
    if (first === undefined) return [];
    const said = ({ cell }: Apart, most: number): string => `"${cut(shownText(cell, model).shown, most)}"`;
    const [one, more] = [all.length === 1, all.length - NAMED];
    return [
      {
        key: `unmerged ${now.name} ${all.map((u) => u.range).join(" ")}`,
        at: `sheet "${now.name}"`,
        seen: one
          ? `${first.range} was one merged cell and is none now: ${said(first, 40)} stands in its first cell alone`
          : `${all.length} merged cells are none now, and what they say stands in their first cells alone: ${listed([...all.slice(0, NAMED).map((u) => `${u.range} ${said(u, 32)}`), ...(more > 0 ? [`${more} more`] : [])])}`,
        fix: `Merge ${one ? "it" : "them"} again, unless ${one ? "it was" : "they were"} to come apart (openpyxl: ws.merge_cells("${first.range}"))`,
        rank: 2,
      },
    ];
  });
