// One sheet's lines in each view. X-A: the sheet line, the cells above its first region, its form pairs, its regions,
// the cells beside them, the row window and the cells below. X-B: the sheet line with its count of cells, then one
// line per row of `address value [number format]`. X-A prints a sheet of low confidence as X-B does, with "layout:
// irregular".
import type { CallRenderer } from "@agentic-office/tools";
import type { ChartLine, SheetView, ShownCell } from "../sheet/projection.ts";
import {
  cellText,
  count,
  counted,
  plural,
  plainCell,
  rowOf,
  shownValue,
  spanText,
  type ClassWords,
} from "./cells.ts";
import { compactRegionLine, printsProfiles, regionLines } from "./regions.ts";
import { windowRows } from "./table.ts";

/** A sheet line's first facts: its name, its used range, and where it is frozen. doc.create's result prints them too. */
export function sheetFacts(
  s: Pick<SheetView, "sheet" | "used" | "frozen"> & { readonly print?: string | null },
): string[] {
  const out = [`sheet "${s.sheet}"`, s.used === "" ? "no cells" : s.used];
  if (s.frozen !== null) out.push(`frozen ${s.frozen}`);
  if (s.print != null) out.push(`prints ${s.print}`);
  return out;
}

/** The columns whose values show ###, or whose text a filled neighbour cuts off, at their width: one line, under the
 * sheet line; none when every value fits. */
export function narrowLines(s: Pick<SheetView, "narrow">): string[] {
  if (s.narrow.length === 0) return [];
  if (s.narrow.every((n) => n.cut === 0)) {
    const each = s.narrow.map(
      (n) => `${n.col} ${plural(n.cells, "cell")} (width ${n.width}, needs ${n.needs})`,
    );
    return [`  columns too narrow, their values show ###: ${each.join(" · ")}`];
  }
  const each = s.narrow.map((n) => {
    const what = [
      ...(n.cells === 0 ? [] : [`${plural(n.cells, "cell")} show ###`]),
      ...(n.cut === 0 ? [] : [`${plural(n.cut, "text")} cut off by the next cell`]),
    ];
    return `${n.col} ${what.join(", ")} (width ${n.width}, needs ${n.needs})`;
  });
  return [`  columns too narrow for their values: ${each.join(" · ")}`];
}

/** "series 1 Summary!$C$3: values Summary!$C$4:$C$9, categories Summary!$A$4:$A$9". */
export function seriesText(s: ChartLine["series"][number], k: number): string {
  const parts = [
    ...(s.values === null ? [] : [`values ${s.values}`]),
    ...(s.categories === null ? [] : [`categories ${s.categories}`]),
  ];
  return `series ${k + 1}${s.name === null ? "" : ` ${s.name}`}: ${parts.join(", ")}`;
}

/** Each chart of the sheet on its own line, under the sheet line: its number, title, type, place and series. */
export function chartLines(s: Pick<SheetView, "charts">): string[] {
  return s.charts.map((c) => {
    const head = `  chart ${c.n} "${c.title ?? "untitled"}" · ${c.type}${c.at === null ? "" : ` at ${c.at}`}`;
    if (c.kept !== null) return `${head} · kept as it is: ${c.kept}`;
    const titled = (t: string | null): string => (t === null ? "none" : `"${t}"`);
    const axes =
      c.axes === null
        ? []
        : [`axis titles: categories ${titled(c.axes.categories)}, values ${titled(c.axes.values)}`];
    return [head, ...c.series.map(seriesText), ...axes].join(" · ");
  });
}

/** The notes the sheet holds, after its charts: each its cell, author and text, the first 20, then a count. */
export function sheetNoteLines(s: Pick<SheetView, "notes">): string[] {
  const shown = s.notes
    .slice(0, NOTES)
    .map((n) => `  note ${n.at}${n.author === "" ? "" : ` by ${n.author}`}: "${n.text}"`);
  return s.notes.length > NOTES ? [...shown, `  and ${s.notes.length - NOTES} more notes`] : shown;
}
const NOTES = 20;

/** The sheet's data validations, after its notes: each its cells and its rule, the first 20, then a count. */
export function validationLines(s: Pick<SheetView, "validations">): string[] {
  const all = s.validations ?? [];
  const shown = all.slice(0, NOTES).map((v) => `  validation ${v.at} · ${v.rule}`);
  return all.length > NOTES ? [...shown, `  and ${all.length - NOTES} more validations`] : shown;
}

/** X-B's rows: the cells of each row on one line, in the order the value holds them. */
export function plainRows(cells: readonly ShownCell[]): string[] {
  const rows: ShownCell[][] = [];
  for (const c of cells) {
    const last = rows.at(-1);
    if (last !== undefined && rowOf(last[0]?.at ?? "") === rowOf(c.at)) last.push(c);
    else rows.push([c]);
  }
  return rows.map((r) => r.map((c) => plainCell(c)).join(" | "));
}

/** X-B's lines for a sheet, whichever view the value holds. */
export function plainSheetLines(s: SheetView, irregular: boolean): string[] {
  const head = sheetFacts(s);
  if (irregular) head.push("layout: irregular");
  head.push(`${count(s.filled)} cells with content`);
  return [
    head.join(" · "),
    ...narrowLines(s),
    ...chartLines(s),
    ...sheetNoteLines(s),
    ...validationLines(s),
    ...plainRows(s.cells),
  ];
}

export interface SheetWords extends ClassWords {
  readonly render: CallRenderer;
}

function windowLines(s: Extract<SheetView, { view: "regions" }>, w: SheetWords): string[] {
  const win = s.window;
  if (win === null || win.rows.length === 0) return [];
  return [
    `  rows ${win.first} to ${win.last} of ${spanText(win.of)}:`,
    ...windowRows(win, "    ", w.classes),
  ];
}

/** X-A's lines for a sheet of regions. */
export function regionSheetLines(
  s: Extract<SheetView, { view: "regions" }>,
  w: SheetWords,
): string[] {
  const head = sheetFacts(s);
  if (s.forms.length > 0)
    head.push(
      s.regions.length === 0 ? "a form" : `a form and ${counted(s.regions.length, "region")}`,
    );
  const out = [
    head.join(" · "),
    ...narrowLines(s),
    ...chartLines(s),
    ...sheetNoteLines(s),
    ...validationLines(s),
  ];
  for (const c of s.above) out.push(`  ${cellText(c, w)}`);
  for (const f of s.forms)
    out.push(`  ${f.label.at} ${shownValue(f.label)} → ${cellText(f.value, w)}`);
  const words = { classes: w.classes, cells: s.cells };
  for (const r of s.regions)
    out.push(
      ...(printsProfiles(r, s.window)
        ? regionLines(r, s.window, words)
        : [`  ${compactRegionLine(r, s.sheet, words, w.render)}`]),
    );
  if (s.outside.length > 0) {
    const where = s.regions.length === 1 ? "the region" : "the regions";
    out.push(`  outside ${where}: ${s.outside.map((c) => cellText(c, w)).join(" · ")}`);
  }
  out.push(...windowLines(s, w));
  for (const c of s.below) out.push(`  ${cellText(c, w)}`);
  return out;
}
