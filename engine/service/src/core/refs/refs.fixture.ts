// Workbooks for core/refs' tests, written part by part: "Items", a list with a header row, data rows of an item, a
// quantity, a price and a Total = B*C written as one shared group, and a total row; "Notes", a second sheet; and
// whatever a case adds: cells, rules, names. A case runs one batch of line items and reopens the draft as the kernel
// does, with the effect guard on what came back.
import type { RefusalReason, SheetEffectDiff } from "@agentic-office/contracts";
import type { DeleteLines, InsertLines, SheetKey } from "@agentic-office/types";
import { partXml } from "../opc/index.ts";
import type { CellModel } from "../sml/index.ts";
import { verifySheetEffect } from "../sheet-write/index.ts";
import {
  book,
  context,
  num,
  reopen,
  row,
  scripted,
  sheetData,
  STYLES,
  type Book,
} from "../sheet-ops/ops.fixture.ts";
import type { SheetOpsContext } from "../sheet-ops/index.ts";
import { composeBatch, type Composed } from "../../session/sheet/phases.ts";
import type { LineOp } from "./index.ts";

export { book, num, reopen, row, scripted, sheetData, type Book };

export interface ItemsSpec {
  /** Data rows, 2 to 1 + rows. */
  readonly rows?: number;
  readonly total?: boolean;
  /** More rows of Items, after the total row. */
  readonly more?: readonly string[];
  /** Before <sheetData> on Items: views. */
  readonly head?: string;
  /** After </sheetData> on Items: rules, merges. */
  readonly tail?: string;
  readonly names?: string;
  /** The body of Notes. */
  readonly notes?: string;
  /** Shared, as Excel writes a filled column; false writes each formula plainly. */
  readonly shared?: boolean;
  /** A table T over the header and data rows, whose Total column has this calculatedColumnFormula. */
  readonly table?: string;
}

const v = (n: number | string): string => `<v>${n}</v>`;

const TABLE_PART = "xl/tables/table1.xml";

function tableXml(ref: string, calculated: string): string {
  const cols = ["Item", "Qty", "Price"].map((n, i) => `<tableColumn id="${i + 1}" name="${n}"/>`);
  const total = `<tableColumn id="4" name="Total"><calculatedColumnFormula>${calculated}</calculatedColumnFormula></tableColumn>`;
  return `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="${ref}" totalsRowCount="0"><tableColumns count="4">${cols.join("")}${total}</tableColumns></table>`;
}

/** The Items book. Strings: Item, Qty, Price, Total, Sum, then x2 and on for the data rows. */
export function items(spec: ItemsSpec = {}): Book {
  const n = spec.rows ?? 5;
  const last = n + 1;
  const strings = [
    "Item",
    "Qty",
    "Price",
    "Total",
    "Sum",
    ...Array.from({ length: n }, (_, i) => `x${i + 2}`),
  ];
  const shared = spec.shared ?? true;
  const d = (r: number): string => {
    if (!shared) return `<f>B${r}*C${r}</f>${v(10 * r * r)}`;
    return r === 2
      ? `<f t="shared" ref="D2:D${last}" si="0">B2*C2</f>${v(40)}`
      : `<f t="shared" si="0"/>${v(10 * r * r)}`;
  };
  const rows = [
    row(1, [
      ["A1", v(0), 't="s"'],
      ["B1", v(1), 't="s"'],
      ["C1", v(2), 't="s"'],
      ["D1", v(3), 't="s"'],
    ]),
    ...Array.from({ length: n }, (_, i) => i + 2).map((r) =>
      row(r, [
        [`A${r}`, v(r + 3), 't="s"'],
        [`B${r}`, v(r)],
        [`C${r}`, v(10 * r), 's="1"'],
        [`D${r}`, d(r), 's="1"'],
      ]),
    ),
    ...(spec.total === false
      ? []
      : [
          row(last + 1, [
            [`A${last + 1}`, v(4), 't="s"'],
            [`D${last + 1}`, `<f>SUM(D2:D${last})</f>${v(0)}`, 's="1"'],
          ]),
        ]),
    ...(spec.more ?? []),
  ];
  const table = spec.table;
  const body = `${spec.head ?? ""}${sheetData(...rows)}${spec.tail ?? ""}`;
  return book({
    sheets: [
      table === undefined
        ? { name: "Items", body }
        : {
            name: "Items",
            body: `${body}<tableParts count="1"><tablePart r:id="rT"/></tableParts>`,
            rels: [{ id: "rT", type: "table", target: "../tables/table1.xml" }],
          },
      { name: "Notes", body: spec.notes ?? sheetData() },
    ],
    styles: STYLES,
    strings,
    ...(spec.names === undefined ? {} : { names: spec.names }),
    ...(table === undefined
      ? {}
      : {
          parts: {
            [TABLE_PART]: {
              contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
              text: tableXml(`A1:D${last}`, table),
            },
          },
        }),
  });
}

export const ITEMS = 1 as SheetKey;
export const NOTES = 2 as SheetKey;

export const insertRows = (
  before: number,
  count = 1,
  extra: Partial<InsertLines> = {},
): InsertLines => ({
  op: "insert",
  sheet: ITEMS,
  axis: "rows",
  before,
  count,
  ...extra,
});
export const insertCols = (
  before: number,
  count = 1,
  extra: Partial<InsertLines> = {},
): InsertLines => ({
  op: "insert",
  sheet: ITEMS,
  axis: "cols",
  before,
  count,
  ...extra,
});
export const deleteRows = (
  first: number,
  last: number,
  expect: readonly string[],
): DeleteLines => ({
  op: "delete",
  sheet: ITEMS,
  axis: "rows",
  spans: [{ first, last, expect }],
});
export const deleteCols = (
  first: number,
  last: number,
  expect: readonly string[],
): DeleteLines => ({
  op: "delete",
  sheet: ITEMS,
  axis: "cols",
  spans: [{ first, last, expect }],
});

export interface Ran {
  readonly outcome: Composed;
  /** The reopened draft of an applied batch. */
  readonly back: Book | null;
  readonly diffs: readonly SheetEffectDiff[];
}

export async function run(
  b: Book,
  ops: readonly LineOp[],
  over: Partial<SheetOpsContext> = {},
): Promise<Ran> {
  const outcome = await composeBatch(b, ops, context(over, scripted({})));
  if (!outcome.ok) return { outcome, back: null, diffs: [] };
  const back = reopen(outcome.next.doc);
  return { outcome, back, diffs: verifySheetEffect(b, back, outcome.effect, outcome.engine) };
}

/** The applied batch's reopened draft, whose effect guard found nothing. */
export async function applied(
  b: Book,
  ops: readonly LineOp[],
  over: Partial<SheetOpsContext> = {},
): Promise<Book & { outcome: Extract<Composed, { ok: true }> }> {
  const r = await run(b, ops, over);
  if (!r.outcome.ok) throw new Error(`refused: ${JSON.stringify(r.outcome.reason)}`);
  if (r.diffs.length > 0) throw new Error(`effect guard: ${JSON.stringify(r.diffs)}`);
  if (r.back === null) throw new Error("no draft");
  return { ...r.back, outcome: r.outcome };
}

export async function refusal<C extends RefusalReason["code"]>(
  b: Book,
  ops: readonly LineOp[],
  code: C,
): Promise<Extract<RefusalReason, { code: C }>> {
  const r = await run(b, ops);
  if (r.outcome.ok || r.outcome.reason.code !== code)
    throw new Error(
      `expected ${code}, got ${r.outcome.ok ? "applied" : JSON.stringify(r.outcome.reason)}`,
    );
  return r.outcome.reason as Extract<RefusalReason, { code: C }>;
}

function cellAt(b: Book, sheet: SheetKey, ref: string): CellModel | undefined {
  const m = /^([A-Z]+)(\d+)$/u.exec(ref);
  const col = (m?.[1] ?? "A").split("").reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  return b.model.sheets.find((s) => s.key === sheet)?.cells.get(Number(m?.[2] ?? 0), col);
}

/** A cell's stored value as the reopened draft holds it, or null when it holds none. */
export function cachedAt(b: Book, sheet: SheetKey, ref: string): string | number | boolean | null {
  const v = cellAt(b, sheet, ref)?.cached ?? null;
  if (v === null) return null;
  if (v.kind === "number") return v.n;
  if (v.kind === "text") return v.s;
  if (v.kind === "bool") return v.b;
  return v.e;
}

/** A cell's input as the reopened draft holds it: a formula's text, a constant's value, or null. */
export function inputAt(b: Book, sheet: SheetKey, ref: string): string | number | boolean | null {
  const i = cellAt(b, sheet, ref)?.input;
  if (i === undefined || i.kind === "empty") return null;
  if (i.kind === "formula") return i.text;
  if (i.kind === "text") return i.s;
  if (i.kind === "number") return i.n;
  if (i.kind === "bool") return i.b;
  return i.e;
}

/** A worksheet part's text, for a case that reads an element no model field holds. */
export function partText(b: Book, sheet: SheetKey): string {
  const part = b.model.sheets.find((x) => x.key === sheet)?.part;
  const r = part == null ? undefined : partXml(b.doc, part);
  if (r === undefined || !r.ok) throw new Error(`sheet ${String(sheet)} does not read`);
  return r.xml.text;
}
