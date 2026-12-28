// What two people do to one workbook in a day, joined: rows under a list on both sides, formulas filled down, sheets
// copied and renamed, figures that another program rounds, and the same join made once more.
import { expect, test } from "vitest";
import { change, compare, join, read, type BookJoined, type BookReading, type JoinOptions } from "../index.ts";
import { book, type Cell, type Rows } from "../testing/books.ts";

async function joined(base: Uint8Array, theirs: Uint8Array, now: Uint8Array, more: Partial<JoinOptions> = {}): Promise<BookJoined> {
  const r = await join({ base, theirs, now }, { author: "Ann Teal", ...more });
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}
async function seen(file: Uint8Array): Promise<BookReading> {
  const r = await read(file);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return r;
}
/** The values of a column of a sheet, from its second row on. */
async function column(file: Uint8Array, sheet: string, letter: string): Promise<unknown[]> {
  return (await seen(file)).cells.filter((c) => c.sheet === sheet && c.cell.startsWith(letter) && c.cell !== `${letter}1`).map((c) => c.value);
}
const formulas = async (file: Uint8Array): Promise<string[]> => (await seen(file)).cells.flatMap((c) => (c.formula === null ? [] : [`${c.sheet}!${c.cell} ${c.formula} ${JSON.stringify(c.value)}`]));

type Priced = readonly [name: string, price: number];
const PRICES: readonly Priced[] = [["Rope", 10], ["Tar", 20], ["Paint", 30]];
const priced = (rows: readonly Priced[]): Cell[][] => [["Article", "Price"], ...rows.map((r) => [...r])];
const total = (rows: readonly Priced[]): Cell[][] => [...priced(rows), ["All", { f: `SUM(B2:B${rows.length + 1})`, v: rows.reduce((n, r) => n + r[1], 0) }]];

test("the rows that each side writes under a list stand in the order they were written in", async () => {
  const under = (who: string): Uint8Array => book({ Costs: priced([...PRICES, [`${who} 1`, 1], [`${who} 2`, 2], [`${who} 3`, 3]]) });
  const r = await joined(book({ Costs: priced(PRICES) }), under("Ann"), under("Bo"));
  expect(await column(r.file, "Costs", "A")).toEqual(["Rope", "Tar", "Paint", "Bo 1", "Bo 2", "Bo 3", "Ann 1", "Ann 2", "Ann 3"]);
  expect((await joined(book({ Costs: priced(PRICES) }), under("Ann"), r.file)).changes).toEqual([]);
});

test("formulas that one side fills down over another block read the cells they read there, whatever rows the other side puts in", async () => {
  const plan = (rows: readonly Priced[], isFilled: boolean): Uint8Array => book({ Plan: [...priced(rows), [], ["Article", "Next year"], ...rows.filter((r) => r[0] !== "Lamps").map((r): Cell[] => [r[0], isFilled ? { f: `B${rows.indexOf(r) + 2}*2`, v: r[1] * 2 } : null])] });
  const more: readonly Priced[] = [...PRICES.slice(0, 1), ["Lamps", 25], ...PRICES.slice(1)];
  for (const [theirs, now] of [[plan(PRICES, true), plan(more, false)], [plan(more, false), plan(PRICES, true)]] as const)
    expect(await formulas((await joined(plan(PRICES, false), theirs, now)).file)).toEqual(["Plan!B8 =B2*2 20", "Plan!B9 =B4*2 40", "Plan!B10 =B5*2 60"]);
});

test("a sum over several sheets keeps its text where a row goes into one of them", async () => {
  const year = (jan: readonly Priced[], feb: number): Uint8Array => book({ Jan: priced(jan), Feb: priced([["Rope", feb]]), Year: [["Rope", { f: "SUM(Jan:Feb!B2)", v: 10 + feb }]] });
  const r = await joined(year(PRICES, 5), year([PRICES[0] as Priced, ["Lamps", 25], ...PRICES.slice(1)], 5), year(PRICES, 7));
  expect(await column(r.file, "Jan", "A")).toEqual(["Rope", "Lamps", "Tar", "Paint"]);
  expect((await formulas(r.file))[0]).toMatch(/^Year!B1 =SUM\(Jan:Feb!B2\)/u);
});

test("a figure whose last digit another program wrote otherwise is no word that got lost", async () => {
  const of = (rate: number, note: string | null): Uint8Array => book({ Rates: [["Berth", "Rate"], ["Pier 1", rate], ["Pier 2", 7, note]] });
  const r = await joined(of(23.344852598745252, null), of(23.34485259874525, "ask Bo"), of(23.344852598745252, null));
  expect(r.changes.map((c) => c.cells)).toEqual(["C3"]);
});

test("a row whose name one side makes longer, and the other prices, is one row", async () => {
  const of = (row: Priced): Uint8Array => book({ Prices: total([PRICES[0] as Priced, row]) });
  const r = await joined(of(["Tar", 20]), of(["Tar, black", 22]), of(["Tar 5 l", 25]));
  expect(await column(r.file, "Prices", "B")).toEqual([10, 25, 35]);
  expect(r.clashes.map((c) => c.line)).toEqual(["Prices!A3", "Prices!B3"]);
});

test("a total stands over the rows that are left where the two sides took out all that it had", async () => {
  const of = (rows: readonly Priced[]): Uint8Array => book({ Costs: total(rows) });
  const r = await joined(of(PRICES), of(PRICES.slice(2)), of([...PRICES.slice(0, 2), ["Oars", 7]]));
  expect(await formulas(r.file)).toEqual(["Costs!B3 =SUM(B2:B2) 7"]);
});

test("a row that both sides changed while one of them sorted the list is known by its name when the join is made once more", async () => {
  const of = (rows: readonly (readonly [string, number, number])[]): Uint8Array => book({ Orders: [["Order", "Pieces", "Price"], ...rows.map((r) => [...r])] });
  const ORDERS = [["O-1", 8, 7], ["O-2", 9, 6], ["O-3", 5, 5]] as const;
  const [base, theirs, now] = [of(ORDERS), of([ORDERS[2], ORDERS[1], ["O-1", 80, 7]]), of([["O-1", 8, 17], ORDERS[1], ORDERS[2]])];
  const r = await joined(base, theirs, now);
  expect(await compare(of([ORDERS[2], ORDERS[1], ["O-1", 80, 17]]), r.file)).toMatchObject({ ok: true, changes: [] });
  expect((await joined(base, theirs, r.file)).changes).toEqual([]);
});

test("a new row comes without the new column that nobody asked for, and the column afterwards with what the row has in it", async () => {
  const of = (rows: Rows): Uint8Array => book({ Costs: rows });
  const [base, theirs] = [of([["What", "Jan"], ["Rent", 10], ["Tea", 20]]), of([["What", "Jan", "Feb"], ["Rent", 10, 11], ["Oars", 7, 8], ["Tea", 20, 21]])];
  const did = await compare(base, theirs);
  if (!did.ok) throw new Error("not compared");
  const row = did.changes.filter((c) => c.now?.includes("Oars"));
  const only = (ids: readonly { readonly id: string }[]): string[] => ids.map((c) => c.id);
  const first = await joined(base, theirs, base, { only: only(row) });
  expect(await column(first.file, "Costs", "A")).toEqual(["Rent", "Oars", "Tea"]);
  const rest = await joined(base, theirs, first.file, { only: only(did.changes.filter((c) => !row.includes(c))) });
  expect(await compare(theirs, rest.file)).toMatchObject({ ok: true, changes: [] });
});

test("a word beside a title that both sides wrote anew stands beside it", async () => {
  const of = (...title: string[]): Uint8Array => book({ Boats: [title, [], ["Gig 1", 24], ["Gig 2", 27]] });
  const r = await joined(of("Boats of the pier"), of("Boats, 2027", "as of May"), of("All boats"));
  expect((await seen(r.file)).cells.slice(0, 2).map((c) => c.value)).toEqual(["All boats", "as of May"]);
  expect(r.clashes).toMatchObject([{ base: "A1: Boats of the pier", theirs: "A1: Boats, 2027", now: "A1: All boats" }]);
});

test("what comes for a sheet that `now` renamed goes there, and not onto the copy it made of it", async () => {
  const more: readonly Priced[] = [["Oars", 7], ["Nets", 8], ["Lamps", 9], ["Buoys", 6]];
  const base = book({ Costs: priced(PRICES) });
  const r = await joined(base, book({ Costs: priced([...PRICES, ["Wax", 4]]) }), book({ "Costs 2027": priced([...PRICES, ...more]), Copy: priced(PRICES) }));
  expect([await column(r.file, "Costs 2027", "A"), await column(r.file, "Copy", "A")]).toEqual([["Rope", "Tar", "Paint", "Oars", "Nets", "Lamps", "Buoys", "Wax"], ["Rope", "Tar", "Paint"]]);
});

test("a sheet that reads another comes once, though a row went out of what it reads", async () => {
  const lookup = (last: number): Rows => [["Rope", { f: `VLOOKUP(A1,Prices!A2:B${last},2,FALSE)`, v: 10 }]];
  const base = book({ Prices: priced(PRICES) });
  const theirs = book({ Prices: priced(PRICES), Order: lookup(4) });
  const r = await joined(base, theirs, book({ Prices: priced(PRICES.slice(0, 2)) }));
  expect((await joined(base, theirs, r.file)).changes).toEqual([]);
});

test("a formula that reads a row which the other side took out says so, and a note tells it", async () => {
  const of = (rows: readonly Priced[], extra: Cell): Uint8Array => book({ Costs: [...priced(rows), [], ["Twice", extra]] });
  const r = await joined(of(PRICES, null), of(PRICES.slice(0, 2), null), of(PRICES, { f: "B4*2", v: 60 }));
  expect(await formulas(r.file)).toEqual(['Costs!B5 =#REF!*2 {"error":"#REF!"}']);
  expect(r.notes).toMatchObject([{ code: "reads_gone", line: "Costs!B5" }]);
});

test("a note that one side writes in a column keeps its heading, though the other side took the empty column out", async () => {
  const of = (hasNote: boolean, note: string | null): Uint8Array => book({ Costs: [["Article", "Price", ...(hasNote ? ["Note"] : [])], ["Rope", 10], ["Tar", 20], ...(note === null ? [] : [["Paint", 30, note]])] });
  const [base, noted, without] = [of(true, null), of(true, "for the mast"), of(false, null)];
  for (const [theirs, now] of [[noted, without], [without, noted]] as const) {
    const r = await joined(base, theirs, now);
    expect(await compare(noted, r.file)).toMatchObject({ ok: true, changes: [] });
    expect(r.clashes).toHaveLength(1);
  }
});

test("what is left over reads the two totals it read, where each side put a row in between them", async () => {
  const budget = (income: readonly Priced[], costs: readonly Priced[]): Uint8Array => {
    const sum = (rows: readonly Priced[]): number => rows.reduce((n, r) => n + r[1], 0);
    const [first, last] = [income.length + 2, income.length + costs.length + 3];
    return book({ Budget: [["What", "Sum"], ...income.map((r) => [...r]), ["All income", { f: `SUM(B2:B${first - 1})`, v: sum(income) }], ...costs.map((r) => [...r]), ["All costs", { f: `SUM(B${first + 1}:B${last - 1})`, v: sum(costs) }], ["Left over", { f: `B${first}-B${last}`, v: sum(income) - sum(costs) }]] });
  };
  const [income, costs]: [Priced[], Priced[]] = [[["Hires", 90], ["Berths", 60]], [["Paint", 30], ["Rope", 10], ["Tar", 20]]];
  const r = await joined(budget(income, costs), budget(income, [...costs.slice(0, 2), ["Oil", 5], ...costs.slice(2)]), budget(income, [["Wax", 4], ...costs]));
  expect(await compare(budget(income, [["Wax", 4], ...costs.slice(0, 2), ["Oil", 5], ...costs.slice(2)]), r.file)).toMatchObject({ ok: true, changes: [] });
  // Each takes Rope out and puts one in, so that all stands as far as before.
  const [oil, wax] = [[costs[0], ["Oil", 5], costs[2]], [["Wax", 4], costs[0], costs[2]]] as unknown as [Priced[], Priced[]];
  const less = await joined(budget(income, costs), budget(income, oil), budget(income, wax));
  expect(await compare(budget(income, [["Wax", 4], costs[0] as Priced, ["Oil", 5], costs[2] as Priced]), less.file)).toMatchObject({ ok: true, changes: [] });
});

test("what one side writes under a heading never stands in the nearly empty column that the other put in its place", async () => {
  const rota = (hasSat: boolean, more: boolean): Uint8Array =>
    book({ Rota: [["Watch", "Fri", hasSat ? "Sat" : null, "Sun"], ["Lamps", "Bo", hasSat ? "Cy" : null, "Di"], ["Ropes", "Di", hasSat ? null : 5350, "Bo"], ["Tiles", "Cy", null, "Ann"], ...(more ? [["Nets", "Ann", "Di", "Cy"]] : [])] });
  // The same with the column over there gone too, so that all others stand one further to the left.
  const narrow = book({ Rota: [["Watch", null, "Sun"], ["Lamps", null, "Di"], ["Ropes", 5350, "Bo"], ["Tiles", null, "Ann"]] });
  const [base, more, without] = [rota(true, false), rota(true, true), rota(false, false)];
  for (const [theirs, now] of [[more, without], [without, more], [more, narrow], [narrow, more]] as const) {
    const r = await joined(base, theirs, now);
    const cells = (await seen(r.file)).cells;
    const at = cells.find((c) => c.cell.endsWith("5") && c.value === "Di")?.cell ?? "";
    // It stands under its own heading, or nowhere without a word of it.
    expect(cells.find((c) => c.cell === at.replace("5", "1"))?.value).toBe("Sat");
    expect(r.clashes.length).toBeGreaterThan(0);
  }
});

test("a comment where `now` took the last column out stays, though the other side writes further right", async () => {
  const of = (rows: Rows): Uint8Array => book({ Boats: rows });
  const [wide, narrow] = [[["Boat", "Fee", "Note"], ["Gig 1", 24, "dry"], ["Gig 2", 27, "new"]], [["Boat", "Fee"], ["Gig 1", 24], ["Gig 2", 27]]];
  const noted = await change(of(narrow), [{ cell: "Boats!C3", comment: "ask Bo" }], { author: "Ann Teal" });
  if (!noted.ok) throw new Error(JSON.stringify(noted));
  const r = await joined(of(wide), of([wide[0] ?? [], [...(wide[1] ?? []), null, "Quill"], wide[2] ?? []]), noted.file);
  expect((await seen(r.file)).lines.filter((l) => l.line.startsWith("note:")).map((l) => l.text)).toEqual([expect.stringContaining("ask Bo")]);
});

test("a balance goes on over the rows of both sides, and is the same when the join is made once more", async () => {
  const ledger = (rows: readonly (readonly [string, number])[]): Uint8Array => {
    let sum = 0;
    // One row has a note alone: the balance goes on past it.
    let last = 0;
    return book({ Ledger: [["No", "In", "Balance"], ...rows.map(([no, paid], k): Cell[] => { if (paid === 0) return [no]; sum += paid; const row: Cell[] = [no, paid, { f: last === 0 ? "B2" : `C${last}+B${k + 2}`, v: sum }]; last = k + 2; return row; })] });
  };
  const ROWS = [["T1", 100], ["T2", 30], ["T3", 20]] as const;
  const [base, theirs, now] = [ledger(ROWS), ledger([...ROWS, ["A1", 5], ["A2", 6]]), ledger([...ROWS, ["see the bank", 0]])];
  const r = await joined(base, theirs, now);
  expect((await column(r.file, "Ledger", "C")).at(-1)).toBe(161);
  expect((await joined(base, theirs, r.file)).changes).toEqual([]);
});

const HIRES: Rows = [["Boat", "Skipper", "Hours", "Fee"], ["Gull", "Ida", 3, 27], ["Heron", "Olaf", 5, 19], ["Plover", "Mona", 2, 33]];
const row = (k: number): readonly Cell[] => HIRES[k] ?? [];
const hired = (rows: Rows): Uint8Array => book({ Hires: rows });

test("a row copied under itself for another boat is the new one, and what is typed meanwhile stays with the first", async () => {
  const copied = hired([row(0), ["Gull", "Ida", 3, 30], ["Smew", "Ida", 3, 27], row(2), row(3)]);
  const seen = await compare(hired(HIRES), copied);
  expect(seen.ok && seen.format === "workbook" && seen.changes.map((c) => [c.kind, c.cells])).toEqual([["text", "D2"], ["added", "3:3"]]);
  const typed = hired([row(0), ["Gull", "Ida", 4, 27], row(2), row(3)]);
  for (const [theirs, now] of [[copied, typed], [typed, copied]] as const)
    expect(await compare(hired([row(0), ["Gull", "Ida", 4, 30], ["Smew", "Ida", 3, 27], row(2), row(3)]), (await joined(hired(HIRES), theirs, now)).file)).toMatchObject({ ok: true, changes: [] });
});

test("a column put in beside a blank one, and a cell typed in the same row, tear no row", async () => {
  const of = (hasNote: boolean, fee: number, state: string): Uint8Array =>
    hired([["Boat", "Skipper", null, ...(hasNote ? ["Note"] : []), "Fee", "State"], ...HIRES.slice(1).map((r, k): Cell[] => [r[0] ?? null, r[1] ?? null, null, ...(hasNote ? [`note ${k}`] : []), k === 1 ? fee : (r[3] ?? null), k === 1 ? state : "open"])]);
  const seen = await compare(of(false, 19, "open"), of(true, 20, "open"));
  expect(seen.ok && seen.changes.map((c) => c.kind)).toEqual(["added", "text"]);
  const r = await joined(of(false, 19, "open"), of(true, 20, "open"), of(false, 19, "void"));
  expect(await compare(of(true, 20, "void"), r.file)).toMatchObject({ ok: true, changes: [] });
  expect(r.clashes).toEqual([]);
});

test("a sheet takes the name that another gives up, and two may trade theirs", async () => {
  const names = async (file: Uint8Array): Promise<string[]> => (await seen(file)).sheets.map((s) => s.name);
  const of = (...sheets: readonly string[]): Uint8Array => book(Object.fromEntries(sheets.map((name, k) => [name, [["Boat", "Fee"], ...[1, 2, 3].map((n) => [`Gig ${k}${n}`, k * 10 + n])]])));
  const [base, now] = [of("This week", "Last week"), book({ "This week": [["Boat", "Fee"], ["Gig 01", 77], ["Gig 02", 2], ["Gig 03", 3]], "Last week": [["Boat", "Fee"], ["Gig 11", 11], ["Gig 12", 12], ["Gig 13", 13]] })];
  expect(await names((await joined(base, of("Last week", "Older"), now)).file)).toEqual(["Last week", "Older"]);
  expect(await names((await joined(base, of("Last week", "This week"), now)).file)).toEqual(["Last week", "This week"]);
});

test("where a new row crosses a column that the other side took out, the clash says what stands there", async () => {
  const [more, narrow] = [hired([...HIRES.slice(0, 2), ["Smew", "Per", 6, 44], ...HIRES.slice(2)]), hired(HIRES.map((r) => r.slice(0, 3)))];
  expect((await joined(hired(HIRES), more, narrow)).clashes).toMatchObject([{ base: null, theirs: "D3: 44", now: null, stands: "theirs" }]);
  expect((await joined(hired(HIRES), narrow, more)).clashes).toMatchObject([{ base: "D:D: Fee | 27 | 19 | 33", theirs: null, now: "D:D: Fee | 27 | 44 | 19 | 33", stands: "now" }]);
});
