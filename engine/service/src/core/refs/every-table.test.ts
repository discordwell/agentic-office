// A table, the filter in it and a pivot table's source over it hold the same rows and columns once lines go in or out, wherever that
// is, and each cell of the column it works out reads its own row. What is right is the same table written without those lines.
import { expect, test } from "vitest";
import type { PartName } from "@agentic-office/types";
import { deleteCols, deleteRows, insertCols, insertRows, row, run, sheetData, type Book } from "./refs.fixture.ts";
import { AMOUNT, both, CT, NS, parts, pivot } from "./parts/parts.fixture.ts";
import { partSource } from "./parts/xml.ts";

const [HEADS, ROWS] = [["Item", "Qty", "Price", "Amount"], [4, 5, 6, 7, 8]];
const letter = (col: number): string => String.fromCharCode(64 + col);
const text = (at: string, s: string): readonly [string, string, string] => [at, `<is><t>${s}</t></is>`, 't="inlineStr"'];

interface Of {
  readonly heads?: readonly string[];
  /** Its rows, each by the number its cells are made of. */
  readonly rows?: readonly number[];
  readonly pivoted?: boolean;
  /** Its worked-out column reads cells by their addresses, and not by the table's own names. */
  readonly plain?: boolean;
  /** The formulas of another sheet. */
  readonly reads?: readonly string[];
}
/** A table T from B3 with a totals row and a filter on Price, a title above it and a note under it. */
function tabled({ heads = HEADS, rows = ROWS, pivoted = false, plain = false, reads = [] }: Of = {}): Book {
  const last = 3 + rows.length;
  const right = letter(1 + heads.length);
  const place = (h: string, r: number): string => `${letter(2 + heads.indexOf(h))}${r}`;
  const amount = (r: number): string => (plain ? `${place("Qty", r)}*${place("Price", r)}` : AMOUNT);
  const cell = (h: string, k: number, n: number, r: number): readonly [string, string, string?] =>
    h === "Item" ? text(`${letter(k + 2)}${r}`, `r${n}`) : [`${letter(k + 2)}${r}`, h === "Amount" ? `<f>${amount(r)}</f><v>${n * n * 10}</v>` : `<v>${h === "Qty" ? n : n * 10}</v>`];
  const column = (h: string, k: number): string =>
    `<tableColumn id="${k + 1}" name="${h}"${h === "Item" ? ' totalsRowLabel="Total"' : ""}${h === "Amount" ? ` totalsRowFunction="sum"><calculatedColumnFormula>${amount(4)}</calculatedColumnFormula></tableColumn>` : "/>"}`;
  const filter = heads.includes("Price") ? `<filterColumn colId="${heads.indexOf("Price")}"><customFilters><customFilter operator="greaterThan" val="0"/></customFilters></filterColumn>` : "";
  const table = `<table xmlns="${NS.sml}" id="1" name="T" displayName="T" ref="B3:${right}${last + 1}" totalsRowCount="1"><autoFilter ref="B3:${right}${last}">${filter}</autoFilter><tableColumns count="${heads.length}">${heads.map(column).join("")}</tableColumns></table>`;
  const spec = { tail: '<tableParts count="1"><tablePart r:id="rT"/></tableParts>', rels: [{ id: "rT", type: "table", target: "../tables/table1.xml" }], parts: { "xl/tables/table1.xml": { contentType: `${CT}.spreadsheetml.table+xml`, text: table } } };
  return parts({
    ...(pivoted ? both(pivot("Other", "H1:I6", "Data", `B3:${right}${last}`), spec) : spec),
    data: sheetData(
      row(1, [text("C1", "title")]),
      row(3, heads.map((h, k) => text(`${letter(k + 2)}3`, h))),
      ...rows.map((n, i) => row(4 + i, heads.map((h, k) => cell(h, k, n, 4 + i)))),
      row(last + 1, [...(heads.includes("Item") ? [text(`B${last + 1}`, "Total")] : []), ...(heads.includes("Amount") ? [[`${right}${last + 1}`, "<f>SUBTOTAL(109,T[Amount])</f><v>0</v>"] as const] : [])]),
      row(last + 3, [text(`B${last + 3}`, "note")]),
    ),
    other: sheetData(...reads.map((f, k) => row(k + 1, [[`A${k + 1}`, `<f>${f}</f><v>0</v>`]]))),
  });
}

/** The table by what its places hold, but for what stands in new rows and columns: of new rows how many it has. */
function told(b: Book): unknown {
  const cells = b.model.sheets[0]?.cells;
  if (b.model.sheets[0]?.tables.length === 0) return "no table";
  const at = (r: number, c: number): string => {
    const { cached: v, formula } = cells?.get(r, c) ?? {};
    return formula?.stored ?? (v == null ? "" : v.kind === "number" ? String(v.n) : v.kind === "text" ? v.s : v.kind);
  };
  const isNew = (s: string): boolean => s === "" || /^Column\d$/u.test(s) || s === AMOUNT || /^[A-Z]\d+\*[A-Z]\d+$/u.test(s);
  const held = (top: number, left: number, bottom: number, right: number): string => {
    const lines = Array.from({ length: bottom - top + 1 }, (_, i) => Array.from({ length: right - left + 1 }, (_, k) => at(top + i, left + k)).filter((s) => !isNew(s)));
    return `${lines.filter((l) => l.length > 0).map((l) => l.join(" ")).join(", ")}${lines.length < 2 ? "" : `; ${lines.filter((l) => l.length === 0).length} new`}`;
  };
  const range = (ref: string): string => {
    const [, c1 = "", r1, c2 = c1, r2 = r1] = /^\$?([A-Z])\$?(\d+)(?::\$?([A-Z])\$?(\d+))?$/u.exec(ref) ?? [];
    return held(Number(r1), c1.charCodeAt(0) - 64, Number(r2), c2.charCodeAt(0) - 64);
  };
  const xml = partSource(b.doc, "/xl/tables/table1.xml" as PartName);
  const [table = "", filter = ""] = [...xml.matchAll(/ ref="([^"]*)"/gu)].map((m) => m[1] ?? "");
  const names = [...xml.matchAll(/<tableColumn [^>]*?name="([^"]*)"/gu)].map((m) => m[1] ?? "");
  const t = b.model.sheets[0]?.tables[0]?.range ?? { top: 0, left: 0, bottom: -1, right: -1 };
  const inTable = Array.from({ length: t.bottom - t.top - 1 }, (_, k) => t.top + 1 + k);
  // A formula by the headings of what it reads and how far from its row that is.
  const read = (f: string, r: number): string => f.replace(/\b([A-Z])(\d+)\b/gu, (_, c: string, n: string) => `${at(t.top, c.charCodeAt(0) - 64)}${Number(n) - r}`);
  const column = read(/<calculatedColumnFormula>([^<]*)/u.exec(xml)?.[1] ?? "", t.top + 1);
  const source = b.model.kept.find((k) => k.kind === "pivot_cache")?.reads[0]?.range;
  return {
    table: range(table),
    filter: `${range(filter)} on ${names[Number(/colId="(\d+)"/u.exec(xml)?.[1])]}`,
    ...(source === undefined ? {} : { source: held(source.top, source.left, source.bottom, source.right) }),
    heads: names.filter((n) => !isNew(n)),
    named: names.every((n, k) => n !== "" && n === at(t.top, t.left + k)) && Number(/<tableColumns count="(\d+)"/u.exec(xml)?.[1]) === t.right - t.left + 1,
    column,
    others: names.includes("Amount") ? inTable.filter((r) => read(at(r, t.left + names.indexOf("Amount")), r) !== column) : [],
    reads: (b.model.sheets[1]?.cells.rowNumbers() ?? []).map((r) => (b.model.sheets[1]?.cells.get(r, 1)?.formula?.stored ?? "").replace(/(?<=Data!)[$A-Z\d]+(?::[$A-Z\d]+)?/u, range)),
  };
}

const READS = ["SUM(T[Amount])", "SUM(Data!C4:C8)", "MAX(Data!$B$3:$E$8)", "Data!E9"];
const labels = (first: number, last: number): string[] => ["title", "", "Item", ...ROWS.map((n) => `r${n}`), "Total", "", "note"].slice(first - 1, last);

test("rows that go in stand in a table, its filter and what counts it where they are under its heading, and above its total", async () => {
  for (const b of [tabled({ pivoted: true, reads: READS }), tabled({ plain: true })])
    for (let k = 1; k <= 11; k++) {
      const r = await run(b, [insertRows(k, 2)]);
      if (r.back === null) throw new Error(`at ${k}: ${JSON.stringify(r.outcome)}`);
      const want = JSON.stringify(told(b)).replaceAll("0 new", k > 3 && k < 10 ? "2 new" : "0 new");
      expect([k, r.diffs, told(r.back)]).toEqual([k, [], JSON.parse(want)]);
    }
});

test("rows that go out leave the table of the others, but none loses its heading or all its rows and stays", async () => {
  const spans = Array.from({ length: 11 }, (_, i) => Array.from({ length: 11 - i }, (_k, n) => [i + 1, i + 1 + n] as const)).flat();
  for (const plain of [false, true])
    for (const [first, last] of spans) {
      const [r, rows] = [await run(tabled({ plain }), [deleteRows(first, last, labels(first, last))]), ROWS.filter((n) => n < first || n > last)];
      const now = r.back === null ? (r.outcome.ok ? "" : r.outcome.reason.code) : told(r.back);
      const whole = first <= 3 && last >= 9;
      // Without its total the table ends with its last row.
      const left = (): unknown => JSON.parse(JSON.stringify(told(tabled({ rows, plain }))).replace(first <= 9 && last >= 9 ? /, Total [^;]*/u : "", ""));
      expect([first, last, r.diffs, now]).toEqual([first, last, [], whole ? "no table" : (first <= 3 && last >= 3) || rows.length === 0 ? "would_break_references" : left()]);
    }
  for (const [first, last] of [[3, 3], [4, 8]] as const) expect((await run(tabled({ pivoted: true }), [deleteRows(first, last, labels(first, last))])).outcome).toMatchObject({ ok: false });
});

test("columns that go in have a heading of their own, and those that go out leave the others, where nothing reads them", async () => {
  const b = tabled({ reads: READS });
  for (let k = 1; k <= 7; k++) {
    const r = await run(b, [insertCols(k, 2)]);
    if (r.back === null) throw new Error(`at ${k}: ${JSON.stringify(r.outcome)}`);
    expect([k, r.diffs, told(r.back), r.back.model.sheets[0]?.tables[0]?.columns.length]).toEqual([k, [], told(b), k > 2 && k < 6 ? 6 : 4]);
  }
  const region = await run(b, [insertCols(4, 1, { header: "Region" })]);
  expect(region.back === null ? region.outcome : told(region.back)).toMatchObject({ named: true, heads: ["Item", "Qty", "Region", "Price", "Amount"] });
  expect((await run(b, [insertCols(4, 1, { header: "qty" })])).outcome).toMatchObject({ reason: { code: "duplicate_header" } });
  for (let first = 1; first <= 6; first++)
    for (let last = first; last <= 6; last++) {
      const [r, heads] = [await run(tabled(), [deleteCols(first, last, ["", "Item", "title", "Price", "Amount", ""].slice(first - 1, last))]), HEADS.filter((_, k) => k + 2 < first || k + 2 > last)];
      const worked = heads.includes("Amount") && !(heads.includes("Qty") && heads.includes("Price"));
      expect([first, last, r.diffs, r.back === null ? (r.outcome.ok ? "" : r.outcome.reason.code) : told(r.back)]).toEqual([first, last, [], heads.length === 0 ? "no table" : worked ? "would_break_references" : told(tabled({ heads }))]);
    }
  for (const k of [3, 4, 5]) expect((await run(tabled({ pivoted: true }), [insertCols(k)])).outcome).toMatchObject({ reason: { code: "kept_part_refers" } });
});
