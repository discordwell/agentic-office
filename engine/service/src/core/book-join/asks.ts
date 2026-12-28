// What of the things beside a sheet's cells `theirs` brings: for each one that it put in, changed or took out, the one it
// takes the place of, and what `now` did to the same one meanwhile.
import type { Area, SheetKey } from "@agentic-office/types";
import type { Both, SheetDiff, SheetMap, ThingsDiff } from "../book-pairs/index.ts";
import { itemOf } from "../book-pairs/index.ts";
import type { SheetModel } from "../sml/index.ts";
import { rowsOn, type Route, type Routes } from "./formulas.ts";

/** One sheet of `theirs` going onto one of the file made. */
export interface Onto {
  /** Its sheet in `theirs`, and what that did to it. */
  readonly sheet: SheetModel;
  readonly did: ThingsDiff;
  /** Where its lines were in base; null for a sheet that `theirs` put in. */
  readonly lines: SheetMap | null;
  /** Whether a cell of it stands on a line that comes over as a new one. */
  readonly isNew: (row: number, col: number) => boolean;
  /** The change by which `theirs` put in the row or the column of a cell, by itemOf; null for one it did not, or that is not to come over. */
  readonly newLine: (row: number, col: number) => string | null;
  /** What `now` did to the same sheet; null for a sheet that `theirs` put in. */
  readonly meanwhile: { readonly s: SheetDiff; readonly did: ThingsDiff } | null;
  /** The sheet of the file made. */
  readonly key: SheetKey;
  readonly routes: { readonly theirs: Routes; readonly now: Routes; /** Of the file made to itself. */ readonly made: Routes };
  /** The name of a change of `theirs`, by its kind and place there; null for one that is not to come over. */
  readonly item: (kind: string, k: number) => string | null;
}

/** One thing that comes over. `T` is the model's: of `theirs` in `put`, of `now` in `cut`. */
export interface Ask<T> {
  readonly item: string;
  /** What it was in base; null for one that `theirs` put in. */
  readonly old: T | null;
  readonly put: T | null;
  readonly cut: readonly T[];
  /** The change that `now` made to the same thing, by its name there. */
  readonly its: string | null;
  /** Its cells are only more or fewer, with their lines: "theirs" where they are so in `theirs` alone. */
  readonly grew: "theirs" | "both" | null;
  /** `now` has it over more or fewer lines, whatever `theirs` did to it. */
  readonly isLedNow: boolean;
}

const spanned = (r: Route, a: Area): Area | null => {
  const whole = (first: number, last: number, most: number): boolean => first === 1 && last === most;
  const rows = whole(a.top, a.bottom, 1_048_576) ? ([1, a.bottom] as const) : rowsOn(r, a.left, a.right).span(a.top, a.bottom);
  const cols = whole(a.left, a.right, 16_384) ? ([1, a.right] as const) : r.cols.span(a.left, a.right);
  return rows === null || cols === null ? null : { top: rows[0], bottom: rows[1], left: cols[0], right: cols[1] };
};
/** Where cells of a sheet of one version stand in the file made; those that are not there left out. */
export function ledAreas(routes: Routes, sheet: SheetKey, areas: readonly Area[]): Area[] {
  const r = routes.sheets.get(sheet);
  return r === undefined ? [] : areas.flatMap((a) => spanned(r, a) ?? []);
}
export const meets = (a: Area, b: Area): boolean => a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;
export const isOne = (a: Area, b: Area): boolean => a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right;
export const union = (a: Area, b: Area): Area => ({ top: Math.min(a.top, b.top), left: Math.min(a.left, b.left), bottom: Math.max(a.bottom, b.bottom), right: Math.max(a.right, b.right) });

export interface KindOf<T> {
  readonly name: string;
  readonly changes: (t: ThingsDiff) => readonly Both<T>[];
  readonly all: (s: SheetModel) => readonly T[];
  readonly areas: (x: T) => readonly Area[];
  /** Two of them cannot hold one cell. */
  readonly alone: boolean;
  /** Whether one was changed only in what stays beside another change of it, as the error that a list of choices says. */
  readonly isBeside?: (old: T, now: T) => boolean;
}

/** Whether the two hold a cell of the file made together. */
function isOver<T>(kind: KindOf<T>, o: Onto, a: T, b: T): boolean {
  const { meanwhile, routes, sheet } = o;
  if (meanwhile === null) return false;
  const [x, y] = [ledAreas(routes.theirs, sheet.key, kind.areas(a)), ledAreas(routes.now, meanwhile.s.now.key, kind.areas(b))];
  return x.some((p) => y.some((q) => meets(p, q)));
}

/** What a table of `now` is called in the file made. */
export const calledNow = (o: Onto, name: string): string => o.routes.now.tables?.get(name.toLowerCase()) ?? name;
/** What a table of `theirs` is called there. */
export const calledTheirs = (o: Onto, name: string): string => o.routes.theirs.tables?.get(name.toLowerCase()) ?? name;

export function asksOf<T>(kind: KindOf<T>, o: Onto): Ask<T>[] {
  const own = o.meanwhile === null ? [] : kind.changes(o.meanwhile.did);
  const its = (k: number): string | null => (o.meanwhile === null || own[k]?.grew === true ? null : itemOf.thing(o.meanwhile.s, kind.name, k));
  const out: Ask<T>[] = [];
  const met = new Set<T>();
  for (const [k, c] of kind.changes(o.did).entries()) {
    if (c.now !== null) met.add(c.now);
    const item = o.item(kind.name, k);
    if (item === null) continue;
    if (c.old === null) {
      // Both put one in at the same cells.
      const over = c.now === null || !kind.alone ? [] : own.flatMap((x, n) => (x.old === null && x.now !== null && c.now !== null && isOver(kind, o, c.now, x.now) ? [n] : []));
      out.push({ item, old: null, put: c.now, cut: over.flatMap((n) => own[n]?.now ?? []), its: over[0] === undefined ? null : its(over[0]), grew: null, isLedNow: false });
      continue;
    }
    const n = own.findIndex((x) => x.old === c.old);
    const is = n < 0 ? ((o.meanwhile?.did.stands.get(c.old) as T | undefined) ?? null) : (own[n]?.now ?? null);
    out.push({ item, old: c.old, put: c.now, cut: is === null ? [] : [is], its: n < 0 || (is !== null && c.now !== null && kind.isBeside?.(c.old, is) === true) ? null : its(n), grew: c.grew !== true ? null : n < 0 ? "theirs" : "both", isLedNow: own[n]?.grew === true });
  }
  // What stands on lines that are new comes with them, without a word of its own.
  const stood = new Set(o.did.stands.values());
  const isNew = (x: T): boolean => { const [a] = kind.areas(x); return a === undefined ? o.meanwhile === null : o.isNew(a.top, a.left); };
  for (const x of kind.all(o.sheet)) if (!met.has(x) && !stood.has(x) && isNew(x)) out.push({ item: "", old: null, put: x, cut: [], its: null, grew: null, isLedNow: false });
  return out;
}
