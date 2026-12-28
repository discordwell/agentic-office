// Ranges made Excel tables, as Format as Table makes them: the range's first row is the header, each of its cells a
// distinct name; the table takes the first free name "TableN" unless one is given, and Excel's default style. A
// range that crosses a table, a merge or a part of the sheet's own filter is refused, never resized; one that holds the
// filter whole takes its buttons over (filter-taken.ts); one that begins where a table does and runs on past it grows
// that table (table-grown.ts); a range that is a table already, of the name and style asked, as rows inserted in the
// same batch can make it, asks for nothing.
import type { RefusalReason, SheetEffect, SheetLayoutFact } from "@agentic-office/contracts";
import {
  formatA1,
  type CellAt,
  type FormatCells,
  type PartName,
  type RangeAt,
  type TableIn,
  type ValueInput,
} from "@agentic-office/types";
import { PartPlan } from "../deck-write/parts.ts";
import { partXml } from "../opc/index.ts";
import { shownText } from "../regions/shown.ts";
import { addTable, nameTables } from "../sheet-write/tables.ts";
import { readWorkbook, type SheetModel, type TableModel, type WorkbookModel } from "../sml/index.ts";
import { attr } from "../sml/xml.ts";
import { writableSheet } from "./context.ts";
import { readOnlyWhy } from "./guards.ts";
import { dropFilter, takenFilter, takesFilter } from "./filter-taken.ts";
import { reworded } from "./headings.ts";
import type { TablesComing } from "./own-table.ts";
import { grownSplices, notGrown, pastContent, shrunkTo, tableUnder } from "./table-grown.ts";
import type { SheetDraft } from "./types.ts";

type Declared = NonNullable<SheetEffect["tables"]>[number];
export interface TablesDone {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  readonly facts: readonly SheetLayoutFact[];
  readonly declared: readonly Declared[];
  /** The batch places of the ops that made a table. */
  readonly made: ReadonlySet<number>;
}
type Failed = { readonly reason: RefusalReason; readonly index: number };

const STYLE = /^TableStyle(Light|Medium|Dark)\d{1,2}$/u;
const NAME = /^[\p{L}_\\][\p{L}\p{M}\p{N}_.]{0,254}$/u;
/** A name Excel reads as a cell, Q1, R1C1, R or C, or as a value: a table so called is one it repairs. */
const CELL = /^(?:[A-Z]{1,3}\d+|R\d*(?:C\d*)?|C|TRUE|FALSE)$/iu;
const bad = (index: number, path: string, problem: string, expected: string): Failed => ({
  reason: { code: "invalid_input", issues: [{ path, problem, expected, didYouMean: null }] },
  index,
});
const overlaps = (a: RangeAt, b: RangeAt): boolean =>
  a.sheet === b.sheet &&
  a.top <= b.bottom &&
  b.top <= a.bottom &&
  a.left <= b.right &&
  b.left <= a.right;

/** Whether `t` is the table `asked` would make over `r`: its range, and its name and style where they are given. */
const already = (t: TableModel, r: RangeAt, asked: TableIn): boolean =>
  t.range.top === r.top &&
  t.range.left === r.left &&
  t.range.bottom === r.bottom &&
  t.range.right === r.right &&
  (asked.name === null || t.name.toLowerCase() === asked.name.toLowerCase()) &&
  (asked.style === null || t.style === asked.style);

/** Every name a table or a defined name holds, folded. */
const namesTaken = (model: WorkbookModel): Set<string> =>
  new Set(
    [...model.names, ...model.sheets.flatMap((s) => s.tables)].map((n) => n.name.toLowerCase()),
  );

/** Every name taken, and the largest table id. */
function taken(doc: SheetDraft["doc"], model: WorkbookModel): { names: Set<string>; top: number } {
  const names = namesTaken(model);
  let top = 0;
  for (const s of model.sheets)
    for (const t of s.tables) {
      const r = partXml(doc, t.part);
      const id = r?.ok === true ? Number(attr(r.xml.tokens, r.xml.tokens.root, "id") ?? 0) : 0;
      top = Math.max(top, Number.isFinite(id) ? id : 0);
    }
  return { names, top };
}

/** The header row's names, or why the row cannot head a table. */
function headers(model: WorkbookModel, sheet: SheetModel, r: RangeAt): string[] | string {
  const out: string[] = [];
  for (let col = r.left; col <= r.right; col++) {
    const c = sheet.cells.get(r.top, col);
    const text = c === undefined ? "" : (c.input.kind === "text" ? c.input.s : shownText(c, model).shown).trim();
    const at = formatA1({ top: r.top, left: col, bottom: r.top, right: col }, null);
    if (c !== undefined && readOnlyWhy(c) !== null) return `the header cell ${at} is worked out by an array formula or a pivot, and a table's headings are texts of their own`;
    if (text === "" && c?.input.kind === "formula")
      return `the header cell ${at} holds ${c.input.text}, not worked out yet, and a table's header is text: write the text`;
    if (text === "") return `the header cell ${at} is empty`;
    if (out.some((x) => x.toLowerCase() === text.toLowerCase()))
      return `the header "${text}" is in ${at} and before it`;
    out.push(text);
  }
  return out;
}

function problemOf(sheet: SheetModel, r: RangeAt): string | null {
  if (r.bottom === r.top) return "a table needs its header row and one row of data at least";
  const table = sheet.tables.find((t) => overlaps(t.range, r));
  if (table !== undefined)
    return `it crosses the table "${table.name}" at ${formatA1(table.range, null)}`;
  const merge = sheet.merges.find((m) => overlaps(m, r));
  if (merge !== undefined) return `it crosses the merged cells ${formatA1(merge, null)}`;
  return null;
}

/** Why the sheet's own filter keeps the range from being a table, and what to write; null when it does not. */
function filterProblem(doc: SheetDraft["doc"], sheet: SheetModel, r: RangeAt): readonly [string, string] | null {
  const f = sheet.autoFilter;
  if (f === null || !overlaps(f, r)) return null;
  const on = formatA1(f, null);
  const off = `take the filter on ${on} off first`;
  if (!takesFilter(f, r))
    return [
      `it holds a part of the sheet's filter on ${on}`,
      `a range that holds all of ${on}, its first row the filter's, or ${off}`,
    ];
  return takenFilter(doc, sheet, r) === null ? [`the filter on ${on} holds criteria a table has no form for`, off] : null;
}

interface Item {
  readonly range: RangeAt;
  readonly k: number;
  readonly index: number;
  readonly table: TableIn;
}
interface Grown {
  readonly fact: Extract<SheetLayoutFact, { fact: "table" }>;
  readonly declared: Declared;
}
interface Made {
  readonly name: string;
  readonly style: string;
  readonly columns: readonly string[];
}

function freeName(names: ReadonlySet<string>): string {
  for (let n = 1; ; n++) if (!names.has(`table${n}`)) return `Table${n}`;
}

/** The text of a header cell once the batch has written it; null where it is not known before. */
function comingHeader(model: WorkbookModel, at: CellAt, typed: ValueInput | undefined): string | null {
  if (typeof typed === "string") return typed.startsWith("=") ? null : typed.trim();
  if (typeof typed === "object" && typed !== null && "text" in typed) return typed.text.trim();
  if (typed !== undefined && typed !== null) return null;
  const c = typed === null ? undefined : model.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col);
  return c === undefined ? "" : shownText(c, model).shown.trim();
}

/**
 * The tables `asked` for by the name each takes, folded, in the order sent: the one given, or the first free one; after
 * those of the workbook whose headings the batch types over (headings.ts).
 * `typed`: what the batch writes in a cell.
 */
export function tablesComing(
  model: WorkbookModel,
  asked: readonly { readonly table: TableIn; readonly range: RangeAt }[],
  typed: (at: CellAt) => ValueInput | undefined,
): TablesComing {
  const names = namesTaken(model);
  const coming = reworded(model, typed);
  for (const { table, range } of asked) {
    const sheet = model.sheets.find((s) => s.key === range.sheet);
    const stands = sheet === undefined ? null : tableUnder(sheet, range, table);
    const name = stands?.name ?? table.name ?? freeName(names);
    names.add(name.toLowerCase());
    const columns = Array.from({ length: range.right - range.left + 1 }, (_, k) => {
      const at = { sheet: range.sheet, row: range.top, col: range.left + k };
      return comingHeader(model, at, typed(at));
    });
    coming.set(name.toLowerCase(), { name, range, data: [range.top + 1, range.bottom], columns });
  }
  return coming;
}

/** The table `r` makes: its name, style and header names; or why it cannot be one. */
function tableOf(
  { doc, model }: SheetDraft,
  sheet: SheetModel,
  r: RangeAt,
  item: Item,
  made: { readonly declared: readonly Declared[]; readonly names: ReadonlySet<string> },
): Made | Failed {
  const path = `targets[${item.k}].table`;
  const problem =
    problemOf(sheet, r) ??
    (made.declared.some((d) => d.sheet === r.sheet && overlaps(d.range, r))
      ? "it crosses a table this call makes"
      : null);
  const what = `${formatA1(r, sheet.name)} cannot be a table`;
  if (problem !== null)
    return bad(
      item.index,
      path,
      `${what}: ${problem}`,
      "a range of its own, its first row the headers",
    );
  const filtered = filterProblem(doc, sheet, r);
  if (filtered !== null) return bad(item.index, path, `${what}: ${filtered[0]}`, filtered[1]);
  const columns = headers(model, sheet, r);
  if (typeof columns === "string")
    return bad(item.index, path, `${what}: ${columns}`, "a header row of distinct names");
  const name = item.table.name ?? freeName(made.names);
  if (CELL.test(name))
    return bad(item.index, `${path}.name`, `"${name}" reads as a cell or a value in a formula, and no table is called so`, `a name like ${name}_table`);
  if (!NAME.test(name) || made.names.has(name.toLowerCase()))
    return bad(
      item.index,
      `${path}.name`,
      `"${name}" is taken or is not a table name`,
      "letters, digits and _ with no space, starting with a letter, unused",
    );
  const style = item.table.style ?? "TableStyleMedium2";
  if (!STYLE.test(style))
    return bad(
      item.index,
      `${path}.style`,
      `"${style}" is not a table style`,
      "TableStyleMedium2, TableStyleLight9 or the like",
    );
  return { name, style, columns };
}

/** The standing table under `r` grown to it, or made shorter where it is named: what the plan writes, or why it cannot be. */
function growth(plan: PartPlan, model: WorkbookModel, sheet: SheetModel, r: RangeAt, item: Item): Grown | Failed | null {
  const less = shrunkTo(sheet, r, item.table.name);
  const t = less ?? tableUnder(sheet, r, item.table);
  if (t === null || (less === null && pastContent(sheet, t, r))) return null;
  const columns = headers(model, sheet, r);
  const why = (less === null ? notGrown(sheet, t, r) : null) ?? (typeof columns === "string" ? columns : null);
  const what = `the table ${t.name} on ${formatA1(t.range, sheet.name)} cannot grow to ${formatA1(r, null)}`;
  if (why !== null || typeof columns === "string")
    return bad(item.index, `targets[${item.k}].table`, `${what}: ${why ?? ""}`, "a range the table can grow to");
  for (const s of grownSplices(plan.tokens(t.part), t, r, columns)) plan.splice(t.part, s);
  const fact = { fact: "table", sheet: sheet.name, name: t.name, range: formatA1(r, null), style: t.style ?? "", grown: formatA1(t.range, null) } as const;
  return { fact, declared: { sheet: sheet.key, part: t.part, name: t.name, range: r } };
}

/** The package with the tables' parts, read again. */
function rebuilt(plan: PartPlan, index: number): Pick<TablesDone, "book" | "parts"> | Failed {
  const fault = (id: string): Failed => ({
    reason: { code: "core_fault", guard: "post_write_check", id },
    index,
  });
  const built = plan.build();
  if (!built.ok) return fault(`table_write: ${built.refusal.detail}`);
  const read = readWorkbook(built.doc);
  if (!read.ok) return fault(`reread: ${read.refusal.detail}`);
  return { book: { doc: built.doc, model: read.model }, parts: built.parts };
}

/** The format ops' table targets made, on `book`, in the order sent; `ops` with their batch places. */
export function applyTables(
  book: SheetDraft,
  ops: readonly { readonly op: FormatCells; readonly index: number }[],
  place: (r: RangeAt) => RangeAt | null,
): TablesDone | Failed | null {
  const items = ops.flatMap(({ op, index }) =>
    op.targets.flatMap((t, k): Item[] =>
      t.table === undefined ? [] : [{ range: t.range, k, index, table: t.table }],
    ),
  );
  const first = items[0];
  if (first === undefined) return null;
  const plan = new PartPlan(book.doc);
  const model = book.model;
  const { names, top } = taken(book.doc, model);
  const used: string[] = [];
  const facts: SheetLayoutFact[] = [];
  const declared: Declared[] = [];
  const made = new Set<number>();
  /** The sheets whose own filter a table takes over. */
  const filters: SheetModel[] = [];
  /** The tables' relationships by their sheet's part. */
  const named = new Map<PartName, string[]>();
  let id = top;
  for (const item of items) {
    const sheet = writableSheet(model, item.range.sheet);
    if ("code" in sheet) return { reason: sheet, index: item.index };
    const r = place(item.range);
    if (r === null)
      return bad(
        item.index,
        `targets[${item.k}].range`,
        "the range's lines were deleted",
        "a range of the draft",
      );
    if (sheet.tables.some((t) => already(t, r, item.table))) continue;
    const grown = growth(plan, model, sheet, r, item);
    if (grown !== null) {
      if ("reason" in grown) return grown;
      facts.push(grown.fact);
      declared.push(grown.declared);
      made.add(item.index);
      continue;
    }
    const t = tableOf(book, sheet, r, item, { declared, names });
    if ("reason" in t) return t;
    names.add(t.name.toLowerCase());
    const ref = formatA1(r, null);
    const held = sheet.autoFilter !== null && overlaps(sheet.autoFilter, r) ? sheet.autoFilter : null;
    const filter = held === null ? null : takenFilter(book.doc, sheet, r);
    const spec = { id: ++id, name: t.name, style: t.style, ref, columns: t.columns, ...(filter === null ? {} : { filter }) };
    if (sheet.part === null) throw new RangeError(`sheet ${sheet.name} has no part`);
    const { part, rid } = addTable(plan, sheet.part, spec, used);
    named.set(sheet.part, [...(named.get(sheet.part) ?? []), rid]);
    if (held !== null) filters.push(sheet);
    const over = held === null ? {} : { filter: formatA1(held, null) };
    facts.push({ fact: "table", sheet: sheet.name, name: t.name, range: ref, style: t.style, ...over });
    declared.push({ sheet: sheet.key, part, name: t.name, range: r });
    made.add(item.index);
  }
  if (made.size === 0) return null;
  for (const [part, rids] of named) nameTables(plan, part, rids);
  dropFilter(plan, model, filters);
  const done = rebuilt(plan, first.index);
  if ("reason" in done) return done;
  return { ...done, facts, declared, made };
}
