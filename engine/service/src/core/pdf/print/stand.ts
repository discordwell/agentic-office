// Where a new line stands among the lines round it, and how far what is under it goes down for it.
import type { PdfModel } from "../read/index.ts";
import type { Page } from "../words/page.ts";
import type { Before } from "./before.ts";
import { roleOfBlock } from "./before.ts";
import { plainStep } from "./bare.ts";
import type { House, Role } from "./house.ts";
import { NO_PATHS, opened, type OpenAsk, type RowPaths } from "./open.ts";
import { tableOf, type Like } from "./pattern.ts";
import type { Among, RowAt } from "./rows.ts";
import { shifted, type Opening } from "./shift.ts";
import { pathsOfRow, type SetRow } from "./shapes.ts";

/** The place of a line: its first baseline, how far the next one is to stand under its last, and what goes down. */
export interface Standing {
  readonly base: number;
  readonly gap: number | null;
  readonly level: number;
  readonly paths: RowPaths;
  /** The last baseline of the row over a line that is a row like it, whose rules under it go on under the new one. */
  readonly under: number | null;
}
/** In sizes: a list's step where none shows, the most a gap is kept at, and what a line's letters reach under it. */
const [STEP, MOST, UNDER] = [1.5, 4.5, 0.25];
/** The most lines a refusal says there is room for. */
const MANY = 40;

/**
 * Among rows it is like: as far under the one over it as they are from each other, or in the place of the first.
 * `set`: it as it is set; `follows`: the one over it is a new line like them.
 */
export function amongLike(p: Page, { over, next, rows }: Among, like: Like, set: SetRow, follows: boolean): Standing {
  const { size } = set;
  const [after, before] = [over !== null && (follows || like.same(over)), next !== null && like.same(next)];
  const step = (d: number | undefined): number => (d !== undefined && d > 0.8 * size && d < MOST * size ? d : STEP * size);
  const group = like.row.table ? tableOf(rows, like.row) : rows.filter((r) => like.same(r));
  const at = (r: RowAt, off: number): RowAt | undefined => (group.includes(r) ? group[group.indexOf(r) + off] : undefined);
  const paths = (by: number): RowPaths => pathsOfRow(p, like.row, group, set, by, like.row === next);
  if (after && over !== null) {
    const [row, up] = follows ? [like.row, at(like.row, -1)] : [over, at(over, -1)];
    const d = step(before && next !== null ? next.first - over.last : up === undefined ? undefined : row.first - up.last);
    const base = over.last + d;
    return { base, gap: before ? d : next === null ? null : Math.min(next.first - over.last, MOST * size), level: over.last + UNDER * size, paths: paths(base - like.row.first), under: over.last };
  }
  const first = next ?? like.row;
  const then = at(first, 1);
  const d = step(then === undefined ? undefined : then.first - first.last);
  return { base: first.first, gap: d, level: Math.max(over === null ? 0 : over.last + UNDER * size, first.first - size), paths: paths(first.first - like.row.first), under: null };
}

/** After a line it is not like, or a paragraph's: as far from the next as that was from the one over it. */
export function amongText(p: Page, { over, next }: Among, before: Before | null, house: House, at: { readonly base: number; readonly size: number; readonly role: Role }): Standing | null {
  if (next === null) return null;
  const to = roleOfBlock(p, next.block);
  const kept = before !== null && before.role === at.role ? next.first - before.base : null;
  const gap = Math.min(MOST * at.size, kept ?? house.step(at.role, to) ?? plainStep(at.size, at.size, to));
  const foot = over === null ? 0 : over.last + UNDER * (before?.size ?? at.size);
  // A rule or box that ends nearer to the line over than to the next one is that line's.
  const stay = p.paths.filter((x) => x.rect.bottom <= next.rect.top && (over === null || x.rect.bottom - over.last <= next.rect.top - x.rect.top));
  return { base: at.base, gap, level: over === null ? next.first - at.size : Math.min(foot, next.rect.top), paths: { ...NO_PATHS, stay: new Set(over === null ? [] : stay) }, under: null };
}

export type Room =
  /** The page as it is, or with what stands under the line moved down. */
  | { readonly page: Page; readonly by: number; readonly opening: Opening | null }
  /** No room, but for so many lines; null where nothing is to be moved. */
  | { readonly lines: number | null };

/** Room for a line whose last baseline is `last`; `ask`: its size, the text's foot and what is new on the page already. */
export function roomFor(p: Page, model: PdfModel, next: RowAt | null, s: Standing, last: number, ask: Pick<OpenAsk, "size" | "foot" | "added"> & { readonly fixed: boolean }): Room {
  const free = next === null ? Number.POSITIVE_INFINITY : next.first - last;
  const by = s.gap === null || next === null || free > 0.9 * s.gap ? 0 : Math.round(2 * (last + s.gap - next.first)) / 2;
  const of = (down: number, still: boolean): Opening | null => opened(p, model, { ...ask, level: s.level, by: down, paths: s.paths, still });
  const room = (o: Opening): Room => ({ page: shifted(p, o), by: o.lines.size > 0 ? o.by : 0, opening: o });
  if (by <= 0 && s.under === null) return { page: p, by: 0, opening: null };
  if (ask.fixed) return { lines: null };
  // The last row of a table with room under it takes only the table's rules and sides down with it.
  const own = by <= 0 ? of(last - (s.under ?? last), true) : null;
  if (own !== null) return room(own);
  const need = by > 0 ? by : last - (s.under ?? last);
  const o = of(need, false);
  if (o !== null) return room(o);
  const step = Math.max(s.gap ?? 0, 1.1 * ask.size);
  let lines = 0;
  while (lines < MANY && of((lines + 1) * step, false) !== null) lines++;
  return { lines };
}
