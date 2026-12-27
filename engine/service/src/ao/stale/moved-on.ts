// A text beside a table that moved on, by a quarter or by new figures: a sentence that gave two figures of one row and
// gives one of them anew and the other as it was, "£38.1m, up £1.8m", and one that gives a row's figure of the column
// that its slide's title no longer names. Certain, as each gave the table's own figures before.
import { saysTotal } from "../../core/totals.ts";
import type { Cited } from "./cited.ts";
import { DAY_NAMES } from "./dates.ts";
import { figuresIn, telling, type FigureIn } from "./figures.ts";
import type { Place } from "./places.ts";
import { APART } from "./standing.ts";
import type { ToldOf } from "./told-of-rows.ts";

/** Words by which a figure need not be the table's as it is now. */
const ONCE =
  /(?<!\p{L})(?:budget\p{L}*|plan\p{L}*|target\p{L}*|limit|forecast\p{L}*|estimate\p{L}*|approved|agreed|as (?:at|of)|at the (?:time|end|start)|then|when|once|last|before|former\p{L}*|previous\p{L}*|original\p{L}*|earlier|instead|until|used to|no longer|compared|against|not)(?!\p{L})/iu;

interface Row {
  readonly id: string;
  readonly table: string;
  readonly label: string;
  /** What stands over each cell, and each cell. */
  readonly heads: readonly string[];
  readonly cells: readonly string[];
}
/** A row with the one figure of each cell, null where it holds none or several. */
interface Figured extends Row {
  readonly figures: readonly (FigureIn | null)[];
}
const only = (cell: string): FigureIn | null => {
  const all = figuresIn(cell);
  return all.length === 1 && !/\p{L}{3}/u.test(cell) ? (all[0] ?? null) : null;
};
const key = (text: string): string => text.toLowerCase().replace(/\s+/gu, " ").trim();

function rowsIn(places: readonly Place[]): Row[] {
  const tables = Map.groupBy(places.filter((p) => p.cells !== undefined && p.table !== undefined && p.drawn === undefined), (p) => p.table ?? "");
  return [...tables].flatMap(([table, [head, ...rest]]) =>
    rest.map((p) => ({ id: p.id, table, label: (p.cells?.[0] ?? "").trim(), heads: (head?.cells ?? []).map((h) => h.trim()), cells: (p.cells ?? []).map((c) => c.trim()) })),
  );
}
const figured = (r: Row): Figured => ({ ...r, figures: r.cells.map((c, k) => (k === 0 ? null : only(c))) });

const same = (a: FigureIn, b: FigureIn | null | undefined): boolean => b != null && a.n === b.n && (a.unit === b.unit || a.unit === null || b.unit === null);
const has = (r: Figured, f: FigureIn): boolean => r.figures.some((x) => same(f, x));
const escaped = (t: string): string => t.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&").replace(/\s+/gu, "\\s+");
const names = (text: string, name: string): boolean => /[\p{L}\p{N}]/u.test(name) && new RegExp(`(?<![\\p{L}\\p{N}])${escaped(name)}(?![\\p{L}\\p{N}])`, "iu").test(text);

interface Said {
  readonly place: Place;
  readonly was: Place;
  readonly text: string;
  readonly at: number;
  readonly figures: readonly FigureIn[];
}
/** The sentences with figures of each place that stood before too. */
function sentencesIn(before: readonly Place[], after: readonly Place[]): Said[] {
  const had = new Map(before.map((p) => [p.id, p]));
  return after.flatMap((place): Said[] => {
    const was = had.get(place.id);
    if (was === undefined || place.cells !== undefined || place.kind === "unseen" || place.kind === "running" || place.computed === true || !/\d/u.test(place.text)) return [];
    // Rather one too many than one too few: "£70 up on Q1. In Q3 it was £320" are two.
    const starts = [...place.text.matchAll(/(?<=[.!?])\s+(?=\p{Lu})|\n|^/gu)].map((m) => m.index + m[0].length);
    return starts.flatMap((at, k): Said[] => {
      const text = place.text.slice(at, starts[k + 1]).trimEnd();
      const figures = figuresIn(text);
      return figures.length === 0 || ONCE.test(text) ? [] : [{ place, was, text, at, figures }];
    });
  });
}

/** Whether the word before or after a figure is the one that stood there: "up £49 on June" for "up £49 on May". */
function isKept(text: string, f: FigureIn, old: string, was: FigureIn): boolean {
  const beside = (t: string, x: FigureIn): (string | undefined)[] => [/([\p{L}]+)[\s(+-]*$/u.exec(t.slice(0, x.at))?.[1], /^\s*(\p{L}+)/u.exec(t.slice(x.at + x.text.length))?.[1]];
  const [now, then] = [beside(text, f), beside(old, was)];
  return now.some((w, k) => w !== undefined && w === then[k]);
}

/** A sentence that gave two figures of a row and now gives one as the row has it and one that it no longer has. */
export function halfMoved(before: readonly Place[], after: readonly Place[], rows: { readonly before: readonly Place[]; readonly after: readonly Place[] }): Cited[] {
  const said = sentencesIn(before, after).filter(({ figures }) => figures.length > 1);
  if (said.length === 0) return [];
  const [olds, news] = [rowsIn(rows.before), new Map(rowsIn(rows.after).map((r) => [r.id, r]))];
  const moved = olds.flatMap((was) => {
    const is = news.get(was.id);
    return is === undefined || key(is.label) !== key(was.label) || is.cells.join("|") === was.cells.join("|") ? [] : [{ was: figured(was), is: figured(is) }];
  });
  return said.flatMap(({ place, was: old, text, at, figures }): Cited[] => {
    const gave = figuresIn(old.text);
    return moved.flatMap(({ was, is }): Cited[] => {
      if (gave.filter((f) => has(was, f)).length < 2) return [];
      const anew = figures.filter((f) => has(is, f) && !has(was, f) && (telling(f) || f.unit !== null));
      if (anew.length === 0) return [];
      return figures.flatMap((f): Cited[] => {
        const k = was.figures.findIndex((x) => same(f, x));
        const now = is.figures[k];
        if (k < 1 || now == null || has(is, f) || key(is.heads[k] ?? "") !== key(was.heads[k] ?? "") || !gave.some((g) => same(g, f) && isKept(text, f, old.text, g)) || figures.some((x) => same(x, now))) return [];
        if (f.unit === null && !telling(f) && !names(text, was.label)) return [];
        return APART.test(text.slice(f.at + f.text.length)) ? [] : [{ place, at: at + f.at, shows: f.text, row: is.label, under: is.heads[k] ?? "", now: is.cells[k] ?? "", isChart: false }];
      });
    }).slice(0, 1);
  });
}

/** The sheet of a workbook's cell, "Hires" of "Hires!A3". */
const sheetOf = (p: Place): string | undefined => /^(.+)!\$?[A-Z]+\$?\d+$/u.exec(p.at)?.[1];
/** The title or heading that each place stands under; of a sheet, its first cell with words. */
function titlesOf(places: readonly Place[]): Map<string, Place> {
  let title: Place | undefined;
  let sheet: string | undefined;
  const all = new Map<string, Place>();
  for (const p of places) {
    const own = sheetOf(p);
    if (own === undefined ? p.kind === "head" : own !== sheet) title = p;
    else if (title !== undefined) all.set(p.id, title);
    sheet = own;
  }
  return all;
}

/** Whether a column's heading is a time, "Q2 2031" or "June". */
const isTime = (head: string): boolean => /\p{L}/u.test(head) && (/\d/u.test(head) || (head.match(/\p{L}+/gu) ?? []).some((w) => DAY_NAMES.has(w.toLowerCase())));
/** Whether a sentence speaks of a row: by its label, or of the total where it names no other row. */
const isOf = (text: string, r: Row, all: readonly Row[]): boolean => names(text, r.label) || (saysTotal(r.label) && !all.some((o) => o.table === r.table && !saysTotal(o.label) && names(text, o.label)));

/** A sentence under a title that names the table's newest column now, with a row's figure of the column it named before. */
export function underOldHead(before: readonly Place[], after: readonly Place[], rows: { readonly before: readonly Place[]; readonly after: readonly Place[] }): ToldOf[] {
  const [titles, had] = [titlesOf(after), new Map(before.map((p) => [p.id, p]))];
  const said = sentencesIn(before, after).flatMap((s) => {
    const title = titles.get(s.place.id);
    const old = title === undefined ? undefined : had.get(title.id);
    return title === undefined || old === undefined || old.text === title.text ? [] : [{ ...s, title, old }];
  });
  if (said.length === 0) return [];
  const [olds, news] = [rowsIn(rows.before).map(figured), rowsIn(rows.after).map(figured)];
  const heads = new Set(news.flatMap((r) => r.heads.slice(1)).filter(isTime));
  return said.flatMap(({ place, was, text, at, figures, title, old }): ToldOf[] => {
    const [now, ...others] = [...heads].filter((h) => names(title.text, h));
    if (now === undefined || others.length > 0 || names(old.text, now) || [...heads].some((h) => names(text, h))) return [];
    const olden = figures.flatMap((f) => {
      if ((!telling(f) && f.unit === null) || !figuresIn(was.text).some((g) => same(g, f))) return [];
      const hits = olds.flatMap((r) => r.heads.flatMap((h, k) => (k > 0 && names(old.text, h) && same(f, r.figures[k]) && isOf(text, r, olds) ? [{ r, h }] : [])));
      const [hit] = hits;
      if (hit === undefined || hits.length > 1) return [];
      const is = news.filter((r) => r.table === hit.r.table && key(r.label) === key(hit.r.label));
      const [row] = is;
      const k = row?.heads.indexOf(now) ?? -1;
      const own = row?.figures[k];
      if (row === undefined || is.length > 1 || own == null || same(f, own) || figures.some((x) => same(x, own))) return [];
      return [{ f, label: row.label, under: hit.h, is: row.cells[k] ?? "" }];
    });
    const [first, ...more] = olden;
    if (first === undefined) return [];
    const also = more.map((m) => `, and "${m.f.text}" of "${m.label}", which has "${m.is}"`).join("");
    return [{ kind: "period", place, at: at + first.f.at, shows: first.f.text, seen: `is what "${first.label}" had under "${first.under}", and under "${now}", which the title over it names, it has "${first.is}"${also}` }];
  });
}
