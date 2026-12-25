// A pivot table draws what its source held when somebody last refreshed it, and a program that writes the file draws
// nothing anew: once rows went into the source, or a figure in it changed, the pivot shows the totals of before, and Excel
// goes on showing them unless the file asks for a refresh as it opens.
import { formatA1, type Area, type PartName } from "@agentic-office/types";
import type { OpenDocument } from "@agentic-office/contracts";
import { packagePart, relationshipsOf } from "../../core/index.ts";
import { isFilled } from "../../core/regions/index.ts";
import type { CellModel, KeptPart, SheetModel } from "../../core/sml/index.ts";
import { decodeAttribute } from "../../core/xml/index.ts";
import { listEnd } from "./book-list-rows.ts";
import { movedOut, type Sheets } from "./book-shifted.ts";
import type { BookRead } from "./book-things.ts";
import type { Finding } from "./things.ts";

interface Pivot {
  readonly name: string;
  readonly sheet: SheetModel;
  readonly at: Area;
  /** The sheet and the range it counts, its headings in the first row. */
  readonly on: SheetModel;
  readonly source: Area;
  /** Whether its source is that range itself, and no table or name. */
  readonly byRange: boolean;
  /** The places, from 0, of the source's columns that it groups by, filters on or adds up. */
  readonly used: readonly number[];
  readonly refreshed: boolean;
}

const a1 = (r: Area): string => formatA1(r, null);
const textOf = (doc: OpenDocument, part: PartName | null | undefined): string => (part == null ? "" : (packagePart(doc, part)?.xml?.text ?? ""));

function pivotOf({ doc, model }: BookRead, { kind, part, occupies: [drawn], reads: [source, ...more] }: KeptPart): Pivot[] {
  const [sheet, on] = [drawn, source].map((r) => model.sheets.find((s) => s.key === r?.sheet));
  if (kind !== "pivot_table" || drawn === undefined || source === undefined || more.length > 0 || sheet === undefined || on === undefined) return [];
  const xml = textOf(doc, part);
  const cache = textOf(doc, relationshipsOf(doc, part).find((r) => r.type.endsWith("/pivotCacheDefinition"))?.part);
  const used = [...xml.matchAll(/<pivotField\b([^>]*)>/gu)].flatMap(([, own = ""], k) => (/\saxis="|\sdataField="(?:1|true)"/u.test(own) ? [k] : []));
  return [
    {
      ...{ sheet, at: drawn.range, on, source: source.range, used },
      name: decodeAttribute(/<pivotTableDefinition\b[^>]*?\sname="([^"]*)"/u.exec(xml)?.[1] ?? ""),
      byRange: /<worksheetSource\b[^>]*\sref="/u.test(cache) && !/<worksheetSource\b[^>]*\sname="/u.test(cache),
      refreshed: /<pivotCacheDefinition\b[^>]*\srefreshOnLoad="(?:1|true)"/u.test(cache),
    },
  ];
}
const pivotsOf = (book: BookRead): Pivot[] => book.model.kept.flatMap((k) => pivotOf(book, k));

/** What a cell gives a pivot table; null for a formula whose result the file does not hold. */
function given(c: CellModel | undefined): string | null {
  if (c === undefined || !isFilled(c)) return "";
  const v = c.formula !== null || c.input.kind === "formula" ? c.cached : c.input;
  if (v === null) return null;
  return v.kind === "number" ? String(Number(v.n.toPrecision(12))) : v.kind === "text" ? v.s.trim() : JSON.stringify(v);
}
const drawnIn = (s: SheetModel, at: Area): string =>
  s.cells.rowNumbers().filter((r) => r >= at.top && r <= at.bottom).map((r) => s.cells.row(r).filter((c) => c.at.col >= at.left && c.at.col <= at.right && isFilled(c)).map((c) => `${String(c.at.col)}=${given(c) ?? ""}`).join("\n")).join("\n\n");

/** The lines of a source under its headings, each by what the columns `cols` give in it. */
const linesIn = (s: SheetModel, { top, bottom }: Area, cols: readonly number[]): (string | null)[][] =>
  s.cells.rowNumbers().filter((r) => r > top && r <= bottom).map((r) => cols.map((c) => given(s.cells.get(r, c)))).filter((l) => l.some((v) => v !== ""));

/** How many lines of `a` are none of `b`. */
function besides(a: readonly string[], b: readonly string[]): number {
  const left = new Map<string, number>();
  for (const l of b) left.set(l, (left.get(l) ?? 0) + 1);
  return a.filter((l) => {
    const n = left.get(l) ?? 0;
    left.set(l, n - 1);
    return n <= 0;
  }).length;
}

const isBlank = (s: SheetModel, row: number, { left, right }: Area): boolean => !s.cells.row(row).some((c) => c.at.col >= left && c.at.col <= right && isFilled(c));

/** Where the lines stand that a pivot table is to count now, with those written on under the range it names and without the rows that lines left empty at its foot. */
function sourceNow(x: Sheets, had: Pivot, has: Pivot): Area {
  const isSet = a1(had.source) !== a1(has.source);
  const stands = isSet ? null : movedOut(x, had.on, had.source, false);
  const at = stands?.at ?? has.source;
  let bottom = listEnd(x.rows(had.on).now, had.on, had.source, has.on, at, isSet || stands !== null) ?? at.bottom;
  if (!isBlank(had.on, had.source.bottom, had.source)) while (bottom > at.top + 1 && isBlank(has.on, bottom, at)) bottom--;
  return { ...at, bottom };
}

function staleIn(x: Sheets, had: Pivot, has: Pivot): Finding[] {
  if (x.now.get(had.on) !== has.on || a1(had.at) !== a1(has.at) || drawnIn(had.sheet, had.at) !== drawnIn(has.sheet, has.at)) return [];
  const [source, columns] = [sourceNow(x, had, has), x.cols(had.on)];
  const cols = had.used.flatMap((k) => {
    const [was, width] = [had.source.left + k, had.source.right - had.source.left];
    const is = columns.now.get(was) ?? (columns.moved ? undefined : was);
    return k > width || is === undefined ? [] : [{ was, is }];
  });
  const [old, now] = [linesIn(had.on, had.source, cols.map((c) => c.was)), linesIn(has.on, source, cols.map((c) => c.is))];
  // A column with a formula that no program has worked out yet tells nothing.
  const known = cols.map((_, k) => k).filter((k) => [...old, ...now].every((l) => l[k] !== null));
  const [before, after] = [old, now].map((lines) => lines.map((l) => known.map((k) => l[k]).join("\n")));
  if (known.length === 0 || before === undefined || after === undefined) return [];
  const [fresh, gone] = [besides(after, before), besides(before, after)];
  const isOff = has.byRange && a1(source) !== a1(has.source);
  if (fresh + gone === 0 || (has.refreshed && !isOff)) return [];
  const lines = (n: number, one: string, many: string): string => `${String(n)} ${n === 1 ? `line ${one}` : `lines ${many}`}`;
  const changed = fresh > 0 ? `${lines(fresh, "of its source is", "of its source are")} new or changed` : `${lines(gone, "that it counts is", "that it counts are")} gone from its source`;
  const range = `its source is still ${has.on.name}!${a1(has.source)}, and its lines are ${a1(source)} now`;
  const pivot = `p = next(p for p in wb["${has.sheet.name}"]._pivots if p.name == "${has.name}")`;
  const code = [pivot, ...(isOff ? [`p.cache.cacheSource.worksheetSource.ref = "${a1(source)}"`] : []), ...(has.refreshed ? [] : ["p.cache.refreshOnLoad = True"])].join("; ");
  const set = isOff ? `set its source to ${a1(source)}` : "";
  const refresh = has.refreshed ? "" : "let Excel refresh it as it opens the file";
  const fix = [set, refresh].filter((t) => t !== "").join(" and ");
  return [
    {
      key: `stale pivot ${has.sheet.name} ${has.name}`,
      at: `the pivot table "${has.name}" on sheet "${has.sheet.name}"`,
      seen: has.refreshed ? `${range}, so that a refresh ${source.bottom < has.source.bottom ? "counts an empty line too" : "leaves lines out"}` : `it shows what it showed before, and ${changed}: Excel draws it anew only when it is refreshed${isOff ? `; ${range}` : ""}`,
      fix: `${fix.charAt(0).toUpperCase()}${fix.slice(1)} (openpyxl: ${code})${has.refreshed ? "" : ", and say in your reply that it shows the old figures until then"}`,
      rank: 1,
    },
  ];
}

export function stalePivots(x: Sheets, was: BookRead, now: BookRead): Finding[] {
  const old = pivotsOf(was);
  if (old.length === 0) return [];
  const all = pivotsOf(now);
  return old.flatMap((had) => {
    const has = all.find((p) => p.name === had.name && p.sheet === x.now.get(had.sheet));
    return has === undefined ? [] : staleIn(x, had, has);
  });
}
