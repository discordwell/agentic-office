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
import { listed, type Finding } from "./things.ts";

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
/** What a pivot table shows in the cells `at`, wherever these stand. */
const drawnIn = (s: SheetModel, at: Area): string =>
  s.cells.rowNumbers().filter((r) => r >= at.top && r <= at.bottom).map((r) => s.cells.row(r).filter((c) => c.at.col >= at.left && c.at.col <= at.right && isFilled(c)).map((c) => `${String(c.at.col - at.left)}=${given(c) ?? ""}`).join("\n")).join("\n\n");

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

const counted = (n: number, one: string, many: string): string => `${String(n)} ${n === 1 ? `line ${one}` : `lines ${many}`}`;

/** Where the columns that a pivot table uses stand in the old source and in the new one; undefined for one that is gone. */
const usedNow = (x: Sheets, { on, source, used }: Pivot): { readonly was: number; readonly is: number | undefined }[] => {
  const { now, moved } = x.cols(on);
  return used.filter((k) => k <= source.right - source.left).map((k) => ({ was: source.left + k, is: now.get(source.left + k) ?? (moved ? undefined : source.left + k) }));
};

/** What the lines that a pivot table counts became since it was drawn; "" where they are what they were, or nothing tells. */
function changedIn(had: Pivot, has: Pivot, source: Area, cols: readonly { readonly was: number; readonly is: number | undefined }[]): string {
  const [old, now] = [linesIn(had.on, had.source, cols.map((c) => c.was)), linesIn(has.on, source, cols.flatMap((c) => c.is ?? []))];
  // A column with a formula that no program has worked out yet tells nothing.
  const known = cols.map((_, k) => k).filter((k) => [...old, ...now].every((l) => l[k] !== null));
  const said = (lines: readonly (string | null)[][]): string[] => (known.length === 0 ? [] : lines.map((l) => known.map((k) => l[k]).join("\n")));
  const [fresh, less] = [besides(said(now), said(old)), besides(said(old), said(now))];
  if (fresh > 0) return `${counted(fresh, "of its source is", "of its source are")} new or changed`;
  return less > 0 ? `${counted(less, "that it counts is", "that it counts are")} gone from its source` : "";
}

/** A thing about a pivot table that a change left as it was, with what sets it right in words and in openpyxl's. */
interface Left {
  readonly seen: string;
  readonly fix: string;
  readonly code: string;
}

function staleIn(x: Sheets, had: Pivot, has: Pivot): Finding[] {
  if (x.now.get(had.on) !== has.on || a1(had.at) !== a1(has.at)) return [];
  const stands = movedOut(x, had.sheet, had.at, false);
  // One that somebody drew anew is what its source was then.
  if (drawnIn(had.sheet, had.at) !== drawnIn(has.sheet, stands?.at ?? has.at)) return [];
  const cols = usedNow(x, had);
  const gone = cols.find((c) => c.is === undefined);
  const pivot = { key: `stale pivot ${has.sheet.name} ${has.name}`, at: `the pivot table "${has.name}" on sheet "${has.sheet.name}"`, rank: 1 } as const;
  if (gone !== undefined) {
    const heading = given(had.on.cells.get(had.source.top, gone.was)) ?? "";
    return [{ ...pivot, seen: `it still shows what it made of the column "${heading}", which is gone from its source`, fix: "Take that column out of the pivot table too, or say in your reply that it shows the old figures" }];
  }
  const source = sourceNow(x, had, has);
  const changed = changedIn(had, has, source, cols);
  const isOff = has.byRange && a1(source) !== a1(has.source);
  const left: Left[] = [
    ...(stands === null ? [] : [{ seen: `${stands.moved} moved, and its place is still ${a1(has.at)}, where its cells are ${a1(stands.at)} now, so that a refresh draws it over others`, fix: `set its place to ${a1(stands.at)}`, code: `p.location.ref = "${a1(stands.at)}"` }]),
    ...(changed === "" || has.refreshed ? [] : [{ seen: `it shows what it showed before, and ${changed}: Excel draws it anew only when it is refreshed`, fix: "let Excel refresh it as it opens the file", code: "p.cache.refreshOnLoad = True" }]),
    ...(!isOff || (changed === "" && stands === null) ? [] : [{ seen: `its source is still ${has.on.name}!${a1(has.source)}, and its lines are ${a1(source)} now${has.refreshed ? ", so that a refresh counts others" : ""}`, fix: `set its source to ${a1(source)}`, code: `p.cache.cacheSource.worksheetSource.ref = "${a1(source)}"` }]),
  ];
  if (left.length === 0) return [];
  const fix = listed(left.map((l) => l.fix));
  const code = [`p = next(p for p in wb["${has.sheet.name}"]._pivots if p.name == "${has.name}")`, ...left.map((l) => l.code)].join("; ");
  return [
    {
      ...pivot,
      seen: left.map((l) => l.seen).join("; "),
      fix: `${fix.charAt(0).toUpperCase()}${fix.slice(1)} (openpyxl: ${code})${changed === "" || has.refreshed ? "" : ", and say in your reply that it shows the old figures until then"}`,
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
