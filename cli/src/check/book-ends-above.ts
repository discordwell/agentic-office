// What was set for every row of a list and ends right above the rows a change put under it: its table, a drop-down list,
// a colour rule, a chart, a name. Excel takes such rows in where a person types them; a library that writes the file does not,
// so the new rows are in no chart and no filter, and nothing on the sheet says so. Rows that a total leaves out are said
// by themselves (left-faults.ts), as are the cells that print.
import type { Finding } from "@agentic-office/service/ao/check";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1, parseA1, quoteSheet, type Area } from "@agentic-office/types";
import { listed } from "./book-places.ts";
import { putRows, rowsSaid, type PutRows } from "./book-put-rows.ts";
import type { BookLook } from "./parts.ts";

/** A range of fewer rows than this may be meant for them alone. */
const ROWS = 3;

/** One thing that ends above the rows: what it is, and what makes it go on. */
interface Ends {
  readonly what: string;
  readonly fix: string;
}

const a1 = (r: Area, sheet: string | null = null): string => formatA1(r, sheet);
const endsAt = (r: Area, { first, cols: [left, right], where }: PutRows): boolean =>
  where === "end" && r.bottom === first - 1 && r.bottom - r.top >= ROWS - 1 && r.left <= right && r.right >= left;

/** The cells a chart's series names, on this sheet; null for a name, a typed value or another sheet's. */
function cellsOf(sheet: SheetModel, ref: string | null): Area | null {
  if (ref === null || ref.startsWith('"')) return null;
  const read = parseA1(ref);
  return read.ok && read.whole === null && read.sheet === sheet.name ? read.range : null;
}

function chartsEnding(model: WorkbookModel, rows: PutRows): Ends[] {
  return model.sheets.flatMap((on) =>
    on.charts.flatMap((c): Ends[] => {
      const refs = c.series.flatMap((s) => [s.values, s.categories]).flatMap((r) => cellsOf(rows.sheet, r) ?? []);
      const short = [...new Map(refs.filter((r) => endsAt(r, rows)).map((r) => [a1(r), r] as const)).values()];
      if (short.length === 0) return [];
      const name = `chart ${c.n}${c.title === null || c.title === "" ? "" : ` "${c.title}"`}${on === rows.sheet ? "" : ` of the sheet "${on.name}"`}`;
      const to = short.map((r) => a1({ ...r, bottom: rows.last }, rows.sheet.name));
      return [{ what: name, fix: `have ${name} read ${listed(to)}` }];
    }),
  );
}

/** The names that stand for rows of the list down to its old last one, which every formula and drop-down list reads by them. */
function namesEnding(model: WorkbookModel, rows: PutRows): Ends[] {
  return model.names.flatMap(({ name, builtin, hidden, refs: [ref, ...more] }): Ends[] => {
    if (builtin !== null || hidden || ref?.kind !== "range" || ref.sheet !== rows.sheet.key || more.length > 0 || !endsAt(ref.range, rows)) return [];
    const to = `${quoteSheet(rows.sheet.name)}!${a1({ ...ref.range, bottom: rows.last }).replace(/([A-Z]+)(\d+)/gu, "$$$1$$$2")}`;
    return [{ what: `the name "${name}" (${a1(ref.range)})`, fix: `have the name "${name}" stand for ${to}` }];
  });
}

function endingAbove(model: WorkbookModel, rows: PutRows): Ends[] {
  const { sheet, first, last } = rows;
  const down = (r: Area): string => a1({ ...r, bottom: last });
  /** `all`: every range of such a rule, one of which may hold the new rows by itself. */
  const over = (what: string, at: readonly Area[], all: readonly Area[]): Ends[] =>
    at.filter((r) => endsAt(r, rows) && !all.some((o) => o.top <= first && o.bottom >= last && o.left <= r.left && o.right >= r.right)).map((r) => ({ what: `${what} of ${a1(r)}`, fix: `set ${what} on ${down(r)}` }));
  return [
    ...sheet.tables.filter((t) => !t.totals && t.query === null && endsAt(t.range, rows)).map((t) => ({
      what: `the table "${t.name}" (${a1(t.range)})`,
      fix: `make the table ${down(t.range)} (openpyxl: t = sheet.tables["${t.name}"]; t.ref = t.autoFilter.ref = "${down(t.range)}")`,
    })),
    ...chartsEnding(model, rows),
    ...sheet.validations.flatMap((v) => over(v.type === "list" ? "the drop-down list" : "the input rule", v.at, sheet.validations.flatMap((o) => o.at))),
    ...sheet.conditional.flatMap((c) => over("the colour rule", c.at, sheet.conditional.filter((o) => o.summary === c.summary).flatMap((o) => o.at))),
    ...namesEnding(model, rows),
  ];
}

function finding(model: WorkbookModel, rows: PutRows): Finding[] {
  const ends = [...new Map(endingAbove(model, rows).map((e) => [e.what, e] as const)).values()];
  const [first] = ends;
  if (first === undefined) return [];
  const one = rows.first === rows.last;
  const fix = listed(ends.map((e) => e.fix));
  return [{
    key: `endsabove ${rows.sheet.name} ${rows.first}`,
    at: `sheet "${rows.sheet.name}", ${rowsSaid(rows)}`,
    seen: `new in the list, and ${listed(ends.map((e) => e.what))} still ${ends.length === 1 ? "ends" : "end"} right above ${one ? "it" : "them"}`,
    fix: `${fix.charAt(0).toUpperCase()}${fix.slice(1)}`,
    rank: 1,
  }];
}

export const endsAbove = (look: BookLook): Finding[] => putRows(look).flatMap((r) => finding(look.now.model, r));
