// The cells of a chart line in the ways people give them: `of B3:B6 by A3:A6`, one block with the categories in its first
// column, `data A2:C6`, several ranges, or one range over several series, `series L8:U344 named L7:U7`. Each comes out as
// the line's own form: one range of categories, and a series a row or a column.
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import type { ChartParts, ChartSeries } from "./charts.ts";

const CELL = String.raw`\$?[A-Z]{1,3}\$?[1-9]\d{0,6}`;
const COLS = String.raw`\$?[A-Z]{1,3}:\$?[A-Z]{1,3}`;
const SHEET = String.raw`(?:'(?:[^']|'')+'!|[^\s'!,·]+!)?`;
const RANGE = String.raw`${SHEET}(?:${COLS}|${CELL}(?::${CELL})?)(?![\w:])`;
const LIST = String.raw`${RANGE}(?:(?:,| and|, and| &) ${RANGE})*`;
const ONE = new RegExp(`^${RANGE}$`, "u");
const BY = new RegExp(`^(?:(?:of|from|data|range|source|using):? )?(${LIST}) (?:by|over|against|per|vs\\.?) (${RANGE})$`, "u");
const ACROSS = new RegExp(`^(?:x|x values|x axis|category|labels from):? (${RANGE})$`, "u");
const BLOCK = new RegExp(`^(?:(?:of|from|data|data range|range|source|source data|cells|using):? )?(${LIST})$`, "u");

export const isRange = (s: string): boolean => ONE.test(s);
/** Between two series given on one part, `B3:B6 named B2, C3:C6 named C2`. */
export const NEXT_SERIES: RegExp = new RegExp(`(?:,|,? and) (?=${RANGE}(?: named |,| and |$))`, "u");
const ranges = (list: string): string[] => list.match(new RegExp(RANGE, "gu")) ?? [];

export interface CellsGiven {
  /** The ranges of its values, or, as a block, of the whole chart. */
  readonly values: readonly string[];
  readonly categories: string | null;
  readonly block: boolean;
}

/** The cells a part gives with no word of the line's own; null for a part that gives none. */
export function rangesIn(part: string): CellsGiven | null {
  const by = BY.exec(part);
  if (by !== null) return { values: ranges(by[1] ?? ""), categories: by[2] ?? null, block: false };
  const across = ACROSS.exec(part);
  if (across !== null) return { values: [], categories: across[1] ?? null, block: false };
  const block = BLOCK.exec(part);
  return block === null ? null : { values: ranges(block[1] ?? ""), categories: null, block: true };
}

interface Ranged extends Area {
  readonly sheet: string | null;
}
function areaOf(ref: string): Ranged | null {
  const p = parseA1(ref);
  return p.ok ? { ...p.range, sheet: p.sheet } : null;
}
const written = (a: Ranged): string => formatA1(a, a.sheet);
const wide = (a: Area): number => a.right - a.left + 1;
const tall = (a: Area): number => a.bottom - a.top + 1;

/** An area a line of cells at a time: its columns, or its rows. */
const lines = (a: Ranged, down: boolean): Ranged[] =>
  down
    ? Array.from({ length: wide(a) }, (_, k) => ({ ...a, left: a.left + k, right: a.left + k }))
    : Array.from({ length: tall(a) }, (_, k) => ({ ...a, top: a.top + k, bottom: a.top + k }));

/** Whether the series of an area run down its columns: as its categories do, else along its longer side. */
const down = (a: Area, categories: Area | null): boolean =>
  categories !== null && wide(categories) !== tall(categories) ? tall(categories) > 1 : tall(a) >= wide(a);

/** One range over several rows and columns as a series each, named by the cells of a range of names as long. */
function apart(s: ChartSeries, categories: Area | null): readonly ChartSeries[] | string {
  const a = areaOf(s.values);
  if (a === null || wide(a) === 1 || tall(a) === 1) return [s];
  const name = s.name === null ? null : areaOf(s.name);
  const along = name === null || wide(name) === tall(name) ? down(a, categories) : wide(name) > 1;
  const each = lines(a, along);
  if (each.length > MOST) return tooMany(each.length);
  if (s.name === null) return each.map((x) => ({ ...s, values: written(x) }));
  const names = name === null ? [] : lines(name, along);
  if (names.length === each.length) return each.map((x, k) => ({ ...s, values: written(x), name: written(names[k] ?? x) }));
  const what = along ? "column" : "row";
  return `"series ${s.values} named ${s.name}" is ${each.length} series, one a ${what}: name them by as many cells, as \`series ${s.values} named ${written(namesOf(a, along))}\``;
}

/** The cells right before an area's lines, where their names stand. */
const namesOf = (a: Ranged, along: boolean): Ranged =>
  along ? { ...a, top: Math.max(1, a.top - 1), bottom: Math.max(1, a.top - 1) } : { ...a, left: Math.max(1, a.left - 1), right: Math.max(1, a.left - 1) };

/** The series a chart takes. */
const MOST = 20;
const tooMany = (n: number): string => `a chart takes ${MOST} series, and this line gives ${n}: draw the rest in a chart of their own`;

/** The categories and series of a line with its blocks taken apart, a series a row or a column. */
export function spread(p: ChartParts, blocks: readonly string[]): Pick<ChartParts, "categories" | "series"> | string {
  let { categories } = p;
  const series: ChartSeries[] = [];
  for (const block of blocks) {
    const a = areaOf(block);
    if (a === null || wide(a) === 1 || tall(a) === 1 || categories !== null) {
      series.push({ values: block, name: null, asks: {} });
      continue;
    }
    const [first, ...rest] = lines(a, tall(a) >= wide(a));
    if (rest.length > MOST) return tooMany(rest.length);
    categories = first === undefined ? null : written(first);
    series.push(...rest.map((x) => ({ values: written(x), name: null, asks: {} })));
  }
  const across = categories === null ? null : areaOf(categories);
  for (const s of p.series) {
    const each = apart(s, across);
    if (typeof each === "string") return each;
    series.push(...each);
  }
  return series.length > MOST ? tooMany(series.length) : { categories, series };
}
