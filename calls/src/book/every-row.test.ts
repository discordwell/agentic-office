// Rows put into a list and taken out of it, wherever that is: the list, its sums and all that reads it come to what they come to when
// the list is written anew with those rows. What is right is worked out here, by no formula.
import { modelOf } from "@agentic-office/service/folder/xlsx";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { expect, test } from "vitest";
import { change, type BookEdit } from "../index.ts";
import { book, type Given } from "../testing/book.ts";
import { folderSaved } from "../testing/folder.ts";

type Row = readonly [item: string, qty: number, price: number];
const ROWS: readonly Row[] = [["Rope", 2, 10], ["Tar", 3, 20], ["Oar", 4, 30], ["Sail", 5, 40], ["Pump", 6, 50]];
const FIRST = 2;
const LAST = ROWS.length + 1;
const HEADS = ["Item", "Qty", "Price", "Amount", "Share", "So far", "Tax", "Size"];

/** What each row comes to beside what is typed in it, the sums under the list, and what another sheet reads of it. */
function worked(rows: readonly Row[]): { readonly list: readonly (readonly (string | number)[])[]; readonly sums: readonly number[] } {
  const amounts = rows.map(([, qty, price]) => qty * price);
  const total = amounts.reduce((a, b) => a + b, 0);
  const list = rows.map((r, k): (string | number)[] => {
    const amount = amounts[k] ?? 0;
    return [...r, amount, amount / total, amounts.slice(0, k + 1).reduce((a, b) => a + b, 0), Math.round(amount * 1.9) / 10, r[1] > 4 ? "many" : "few"];
  });
  return { list, sums: [rows.reduce((n, r) => n + r[1], 0), total, total / rows.length, total, Math.max(...amounts), total, rows.filter((r) => r[1] > 4).length] };
}

function stall(table: boolean): Uint8Array {
  const { list, sums } = worked(ROWS);
  const [qty = 0, total = 0, mean = 0, , most = 0, , many = 0] = sums;
  const formulas = (n: number): string[] => [`B${n}*C${n}`, `D${n}/D$${LAST + 1}`, `SUM(D$2:D${n})`, `ROUND(D${n}*0.19,1)`, `IF(B${n}>4,"many","few")`];
  const rows = list.map((r, k): Given[] => [...r.slice(0, 3), ...formulas(k + FIRST).map((f, i) => ({ f, v: r[i + 3] ?? 0 }))]);
  return book(
    [
      {
        name: "Stall",
        rows: [
          HEADS,
          ...rows,
          ["All", { f: `SUM(B2:B${LAST})`, v: qty }, null, { f: `SUM(D2:D${LAST})`, v: total }],
          [],
          ["Mean", { f: `D${LAST + 1}/COUNT(D2:D${LAST})`, v: mean }],
        ],
        ...(table ? { table: { name: "Goods", ref: `A1:H${LAST}`, columns: HEADS } } : {}),
      },
      {
        name: "Sums",
        rows: [[{ f: `SUM(Stall!D2:D${LAST})`, v: total }, { f: "MAX(Amounts)", v: most }, { f: `Stall!D${LAST + 1}`, v: total }, { f: `COUNTIF(Stall!$B$2:$B$${LAST},">4")`, v: many }]],
      },
    ],
    `<definedName name="Amounts">Stall!$D$2:$D$${LAST}</definedName>`,
  );
}

const rounded = (v: string | number): string | number => (typeof v === "number" ? Number(v.toPrecision(9)) : v);
/** The same of a workbook, by where its words stand. */
function held(m: WorkbookModel): unknown {
  const [sheet, sums] = m.sheets;
  const at = (s: typeof sheet, r: number, c: number): string | number => {
    const v = s?.cells.get(r, c)?.cached;
    return v?.kind === "number" ? rounded(v.n) : v?.kind === "text" ? v.s : "";
  };
  const rowOf = (word: string): number => (sheet?.cells.rowNumbers() ?? []).find((r) => at(sheet, r, 1) === word) ?? 0;
  const all = rowOf("All");
  const list = Array.from({ length: Math.max(0, all - FIRST) }, (_, k) => HEADS.map((_h, c) => at(sheet, FIRST + k, c + 1)));
  return { list, sums: [at(sheet, all, 2), at(sheet, all, 4), at(sheet, rowOf("Mean"), 2), ...[1, 2, 3, 4].map((c) => at(sums, 1, c))] };
}
const right = (rows: readonly Row[]): unknown => {
  const w = worked(rows);
  return { list: w.list.map((r) => r.map(rounded)), sums: w.sums.map(rounded) };
};

const NEW: Row = ["Bell", 7, 3];
const MORE: Row = ["Lamp", 1, 90];
/** The list with new rows under rows of the sheet, and without one of them. */
const made = (put: Readonly<Record<number, Row>>, gone: number): Row[] =>
  [1, 2, 3, 4, 5, 6].flatMap((n) => {
    const own = ROWS[n - FIRST];
    const next = put[n];
    return [...(own === undefined || n === gone ? [] : [own]), ...(next === undefined ? [] : [next])];
  });
const typed = ([item, qty, price]: Row): string => `+ | ${item} | ${qty} | ${price}`;
const under = (lines: readonly string[], put: Readonly<Record<number, readonly string[]>>, gone: number): string[] => [
  ...lines.flatMap((l) => [l, ...(put[Number(/^(\d+) \|/u.exec(l)?.[1] ?? 0)] ?? [])]),
  ...(gone === 0 ? [] : [`delete row ${gone}`]),
];

test.for([false, true])("a row that a line of the folder puts in, beside one that goes out or none (in a table: %s)", async (table) => {
  const file = stall(table);
  const [item, qty, price] = NEW;
  for (let k = 1; k <= LAST; k++)
    for (const gone of [0, 2, 4, 6])
      for (const lines of [[typed(NEW)], [`insert 1 row after ${k}`, `A${k + 1}: ${item}`, `B${k + 1}: ${qty}`, `C${k + 1}: ${price}`]]) {
        const r = await folderSaved(file, { "sheets/Stall.md": (ls) => under(ls, { [k]: lines }, gone) });
        expect.soft([lines, k, gone, r.not, held(r.model)]).toEqual([lines, k, gone, [], right(made({ [k]: NEW }, gone))]);
      }
});

test("two rows that a save puts in at two places, and one that goes out", async () => {
  const file = stall(false);
  for (let k = 1; k <= LAST; k++)
    for (let n = k + 1; n <= LAST; n++) {
      const gone = ((k * n) % 5) + FIRST;
      const r = await folderSaved(file, { "sheets/Stall.md": (ls) => under(ls, { [k]: [typed(NEW)], [n]: [typed(MORE)] }, gone) });
      expect.soft([k, n, gone, r.not, held(r.model)]).toEqual([k, n, gone, [], right(made({ [k]: NEW, [n]: MORE }, gone))]);
    }
});

test.for([false, true])("rows that a program's edits put in and take out (in a table: %s)", async (table) => {
  const file = stall(table);
  for (let k = 1; k <= LAST; k++)
    for (const gone of [0, 3, 6]) {
      const edits: BookEdit[] = [{ rows: [NEW], after: `Stall!${k}:${k}` }, ...(gone === 0 ? [] : [{ remove: `Stall!${gone}:${gone}` }])];
      const r = await change(file, edits, { author: "Ann Teal" });
      const m = r.ok && r.format === "workbook" ? modelOf(r.file) : JSON.stringify(r).slice(0, 400);
      expect.soft([k, gone, typeof m === "string" ? m : held(m.model)]).toEqual([k, gone, right(made({ [k]: NEW }, gone))]);
    }
});

const CREWS: readonly (readonly [section: string, crews: readonly (readonly [string, number])[]])[] = [["Wages", [["Perch", 10], ["Tench", 20], ["Roach", 30]]], ["Meals", [["Bleak", 4], ["Chub", 5]]], ["Fares", [["Dace", 7], ["Rudd", 8], ["Ruffe", 9]]]];
type Crews = typeof CREWS;
/** Sections one under another, each with its crews' rates by the factors in row 3, a year beside them, and a subtotal under them; and all of them at the end. */
function costs(crews: Crews): { readonly rows: Given[][]; readonly shown: readonly string[] } {
  const rows: Given[][] = [["Crew costs"], [], [null, null, 1, 2], ["Unit", "Rate", "Q1", "Q2", "Year"]];
  const totals: number[] = [];
  const all = [0, 0];
  const three = (f: readonly [string, string, string], a: number, b: number): Given[] => [{ f: f[0], v: a }, { f: f[1], v: b }, { f: f[2], v: a + b }];
  for (const [section, of] of crews) {
    rows.push([section]);
    const first = rows.length + 1;
    for (const [name, rate] of of) {
      const n = rows.length + 1;
      rows.push([name, rate, ...three([`$B${n}*C$3`, `$B${n}*D$3`, `SUM(C${n}:D${n})`], rate, 2 * rate)]);
    }
    const [last, sum] = [rows.length, of.reduce((x, [, rate]) => x + rate, 0)];
    rows.push([`${section} in all`, null, ...three([`SUM(C${first}:C${last})`, `SUM(D${first}:D${last})`, `SUM(E${first}:E${last})`], sum, 2 * sum)], []);
    totals.push(last + 1);
    all[0] = (all[0] ?? 0) + sum;
  }
  const sums = ["C", "D", "E"].map((c) => totals.map((n) => `${c}${n}`).join("+"));
  rows.push(["All", null, ...three([sums[0] ?? "", sums[1] ?? "", sums[2] ?? ""], all[0] ?? 0, 2 * (all[0] ?? 0))]);
  return { rows, shown: rows.map((r) => r.map((g) => (g !== null && typeof g === "object" ? `${g.f} ${g.v}` : (g ?? ""))).join(" | ")) };
}
const shownIn = (m: WorkbookModel): string[] => {
  const cells = m.sheets[0]?.cells;
  const last = cells?.rowNumbers().at(-1) ?? 0;
  return Array.from({ length: last }, (_, k) => {
    const row = [1, 2, 3, 4, 5].map((c) => {
      const cell = cells?.get(k + 1, c);
      const v = cell?.cached;
      const value = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
      return cell?.formula == null ? value : `${cell.formula.stored} ${value}`;
    });
    while (row.at(-1) === "") row.pop();
    return row.join(" | ");
  });
};

test("a row put in under any row of a section is one of its own: it has their formulas, and the section's sums take it in", async () => {
  const file = book([{ name: "Costs", rows: costs(CREWS).rows }]);
  const starts = CREWS.map((_, k) => 5 + CREWS.slice(0, k).reduce((n, [, of]) => n + of.length + 3, 0));
  for (const [s, [, of]] of CREWS.entries())
    for (let k = 0; k <= of.length; k++) {
      const row = (starts[s] ?? 0) + k;
      const want = CREWS.map(([name, list], n) => [name, n === s ? [...list.slice(0, k), ["Bream", 40] as const, ...list.slice(k)] : list] as const);
      for (const lines of [["+ | Bream | 40"], [`insert 1 row after ${row}`, `${row + 1} | Bream | 40`]]) {
        const r = await folderSaved(file, { "sheets/Costs.md": (ls) => ls.flatMap((l) => (new RegExp(`^(?:${row} \\||A${row}:)`, "u").test(l) ? [l, ...lines] : [l])) });
        expect.soft([row, lines, r.not, shownIn(r.model)]).toEqual([row, lines, [], costs(want).shown]);
      }
    }
});
