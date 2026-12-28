// What formulas read in a workbook made of three versions, where both sides moved the rows and columns they read.
import { describe, expect, it } from "vitest";
import { compare, join, read, type BookJoined } from "../index.ts";
import { book as tabled } from "../testing/book.ts";
import { book, type Rows } from "../testing/books.ts";

async function joined(base: Uint8Array, theirs: Uint8Array, now: Uint8Array): Promise<BookJoined> {
  const r = await join({ base, theirs, now }, { author: "Ann Teal", date: new Date("2027-03-02T09:00:00Z") });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  if (r.format !== "workbook") throw new Error(r.format);
  return r;
}
/** The formulas of a sheet of `file`, with what each comes to. */
async function formulasOf(file: Uint8Array, sheet = "S"): Promise<unknown[]> {
  const r = await read(file, { part: sheet });
  if (!r.ok || r.format !== "workbook") throw new Error("not read");
  return r.cells.filter((c) => c.formula !== null).map((c) => `${c.cell} ${c.formula} ${JSON.stringify(c.value)}`);
}
async function apart(a: Uint8Array, b: Uint8Array): Promise<unknown> {
  const r = await compare(a, b);
  return r.ok ? r.changes.map((c) => [c.kind, c.was, c.now]) : r;
}

type Fee = readonly [name: string, fee: number];
const sum = (fees: readonly Fee[]): number => fees.reduce((n, [, fee]) => n + fee, 0);
/** A list of fees with their sum under it. */
const totalled = (fees: readonly Fee[]): Uint8Array => book({ S: [["Boat", "Fee"], ...fees, ["All", { f: `SUM(B2:B${fees.length + 1})`, v: sum(fees) }]] });
/** A list of fees, each with a formula beside it that comes to `v`. */
const beside = (fees: readonly Fee[], f: (row: number) => string, v: (k: number) => number): Uint8Array =>
  book({ S: [["Boat", "Fee", "More"], ...fees.map(([name, fee], k): Rows[number] => [name, fee, { f: f(k + 2), v: v(k) }])] });

describe("formulas in a join of workbooks", () => {
  it("read what they read where a column was dragged elsewhere, there and back", async () => {
    const at = (heads: readonly string[], rows: readonly (readonly number[])[], rate: (r: number) => string, total: string): Uint8Array =>
      book({ S: [[...heads, "Rate"], ...rows.map((r, k): Rows[number] => [["Ann", "Bo", "Cy"][k] ?? "", ...r, { f: rate(k + 2), v: 10 }])], Sum: [[{ f: total, v: 90 }]] });
    const base = at(["Boat", "Hours", "Fee"], [[2, 20], [3, 30], [4, 40]], (r) => `C${r}/B${r}`, "SUM(S!C2:C4)");
    const theirs = at(["Boat", "Fee", "Hours"], [[20, 2], [30, 3], [40, 4]], (r) => `B${r}/C${r}`, "SUM(S!B2:B4)");
    const r = await joined(base, theirs, base);
    expect([await formulasOf(r.file), await formulasOf(r.file, "Sum")]).toEqual([["D2 =B2/C2 10", "D3 =B3/C3 10", "D4 =B4/C4 10"], ["A1 =SUM(S!B2:B4) 90"]]);
    expect(await formulasOf((await joined(theirs, base, r.file)).file)).toEqual(["D2 =C2/B2 10", "D3 =C3/B3 10", "D4 =C4/B4 10"]);
  });

  it("go on down a list that was sorted, as Excel leaves them", async () => {
    const running = (fees: readonly Fee[]): Uint8Array => beside(fees, (r) => `SUM($B$2:B${r})`, (k) => sum(fees.slice(0, k + 1)));
    const r = await joined(running([["Ann", 100], ["Bo", 220], ["Cy", 10]]), running([["Bo", 220], ["Ann", 100], ["Cy", 10]]), running([["Ann", 100], ["Bo", 220], ["Cy", 30]]));
    expect(await formulasOf(r.file)).toEqual(["C2 =SUM($B$2:B2) 220", "C3 =SUM($B$2:B3) 320", "C4 =SUM($B$2:B4) 350"]);
  });

  it("carry a balance on over the rows of both sides", async () => {
    const balance = (rows: readonly Fee[]): Uint8Array => beside(rows, (r) => (r === 2 ? "B2" : `C${r - 1}+B${r}`), (k) => sum(rows.slice(0, k + 1)));
    const [open, dues, hire]: readonly [Fee, Fee, Fee] = [["Open", 10], ["Dues", 5], ["Hire", 3]];
    const end = await joined(balance([open, dues, hire]), balance([open, dues, hire, ["X", 50]]), balance([open, dues, hire, ["Y", 70]]));
    expect((await formulasOf(end.file)).slice(-2)).toEqual(["C5 =C4+B5 88", "C6 =C5+B6 138"]);
    const among = await joined(balance([open, dues, hire]), balance([open, ["X", 50], dues, hire]), balance([open, ["Y", 70], dues, hire]));
    expect([(await formulasOf(among.file)).slice(-1), among.clashes]).toEqual([["C6 =C5+B6 138"], []]);
    const out = await joined(balance([open, dues, hire]), balance([open, hire]), balance([open, dues, ["Y", 70], hire]));
    expect((await formulasOf(out.file)).slice(-1)).toEqual(["C4 =C3+B4 83"]);
  });

  it("count the rows of both sides in a share of the whole", async () => {
    const shares = (fees: readonly number[]): Uint8Array => {
      const all = fees.map((n): Fee => [`Gig ${n}`, n]);
      return beside(all, (r) => `B${r}/SUM($B$2:$B$${fees.length + 1})`, (k) => (fees[k] ?? 0) / sum(all));
    };
    const r = await joined(shares([10, 30]), shares([10, 30, 20]), shares([10, 30, 40]));
    expect(await formulasOf(r.file)).toEqual(["C2 =B2/SUM($B$2:$B$5) 0.1", "C3 =B3/SUM($B$2:$B$5) 0.3", "C4 =B4/SUM($B$2:$B$5) 0.4", "C5 =B5/SUM($B$2:$B$5) 0.2"]);
  });

  it("sum a row at the edge of a list once the other side took out the first", async () => {
    const [a, b, c, t, n]: readonly Fee[] = [["Ann", 1], ["Bo", 2], ["Cy", 3], ["Tia", 70], ["Ned", 9]];
    if (a === undefined || b === undefined || c === undefined || t === undefined || n === undefined) throw new Error("no rows");
    const r = await joined(totalled([a, b, c]), totalled([a, t, b, c]), totalled([b, c, n]));
    expect(await apart(r.file, totalled([t, b, c, n]))).toEqual([]);
  });

  it("keep every value, and every row once, where the same is joined again", async () => {
    const base: Rows = [["Boat", "Fee"], ["Gig 1", 24], ["Gig 2", 27], ["All", { f: "SUM(B2:B3)", v: 51 }]];
    const theirs: Rows = [["Boat", "Fee"], ["Gig 1", 24], ["Gig 2", 27], ["Gig 3", 30], ["All", { f: "SUM(B2:B4)", v: 81 }]];
    const now = base.map((r, k): Rows[number] => [r[0] ?? null, ["Day", "Mon", "Tue"][k] ?? null, k === 3 ? { f: "SUM(C2:C3)", v: 51 } : (r[1] ?? null)]);
    const [b, t] = [book({ S: base }), book({ S: theirs, New: [["Crew", 1]] })];
    const once = await joined(b, t, book({ S: now, New: [["Tide", 2]] }));
    expect(once.changes.filter((c) => c.part === "sheets").map((c) => c.line)).toEqual(["New (2)"]);
    const again = await joined(b, t, once.file);
    expect([again.file === once.file, await formulasOf(again.file)]).toEqual([true, ["C5 =SUM(C2:C4) 81"]]);
  });

  it("say #REF! where the sheet they read was taken out", async () => {
    const [due, rates]: readonly Rows[] = [[["Due", 1]], [["Rate", 5]]];
    if (due === undefined || rates === undefined) throw new Error("no rows");
    const now = book({ S: [["Due", 1], ["Twice", { f: "Rates!B1*2", v: 10 }]], Rates: rates });
    const r = await joined(book({ S: due, Rates: rates }), book({ S: due }), now);
    expect(await formulasOf(r.file)).toEqual(['B2 =#REF!*2 {"error":"#REF!"}']);
  });

  it("name a table's column as its heading says", async () => {
    const table = (heads: readonly [string, string]): Uint8Array =>
      tabled([
        { name: "S", rows: [heads, ["Gig 1", 3], ["Gig 2", 4]], table: { name: "Boats", ref: "A1:B3", columns: heads } },
        { name: "Sum", rows: [[{ f: `SUM(Boats[${heads[1]}])`, v: 7 }]] },
      ]);
    const r = await joined(table(["Boat", "Hours"]), table(["Boat", "Hrs"]), table(["Boat", "Hours"]));
    expect(await formulasOf(r.file, "Sum")).toEqual(["A1 =SUM(Boats[Hrs]) 7"]);
  });
});

describe("blocks and sheets in a join of workbooks", () => {
  it("keeps a new row in its block where the other side moved the blocks", async () => {
    const [north, south]: readonly Rows[] = [[["North"], ["Ann", 1], ["Bo", 2]], [["South"], ["Cy", 3], ["Di", 4]]];
    if (north === undefined || south === undefined) throw new Error("no rows");
    const grown: Rows = [["North"], ["Ann", 1], ["Al", 9], ["Bo", 2]];
    const r = await joined(book({ S: [...north, ...south] }), book({ S: [...south, ...north] }), book({ S: [...grown, ...south] }));
    expect(await apart(r.file, book({ S: [...south, ...grown] }))).toEqual([]);
  });

  it("tells of a sheet that one side took out and the other changed", async () => {
    const due: Rows = [["Due", 1]];
    const r = await joined(book({ S: due, Rates: [["Rate", 5]] }), book({ S: due, Rates: [["Rate", 6]] }), book({ S: due }));
    expect(r.clashes.map((c) => [c.sheet, c.now, c.stands])).toEqual([["Rates", null, "theirs"]]);
  });

  const FEES: readonly Fee[] = [["Ann", 20], ["Bo", 30], ["Cy", 40]];
  const LIST = book({ S: [["Boat", "Fee"], ...FEES] });
  const total = (f: string, v: number, fees = FEES): Uint8Array => book({ S: [["Boat", "Fee"], ...fees, ["All", { f, v }]] });

  it("a total that one side puts under a list is last, and counts the rows that the other puts there", async () => {
    const [all, row] = [total("SUM(B2:B4)", 90), book({ S: [["Boat", "Fee"], ...FEES, ["Di", 50]] })];
    for (const [theirs, now] of [[all, row], [row, all]] as const) {
      const r = await joined(LIST, theirs, now);
      expect(await formulasOf(r.file)).toEqual(["B6 =SUM(B2:B5) 140"]);
      expect(await apart(LIST, (await joined(r.file, LIST, r.file)).file)).toEqual([]);
      expect((await joined(LIST, theirs, r.file)).changes).toEqual([]);
    }
  });

  it("two totals of one list both stand, and neither counts the other", async () => {
    const r = await joined(LIST, total("SUM(B2:B4)", 90), total("SUM(B2:B4)*2", 180));
    expect(await formulasOf(r.file)).toEqual(["B5 =SUM(B2:B4)*2 180", "B6 =SUM(B2:B4) 90"]);
  });

  it("a sum counts a row that stands since somebody typed in it, and gets shorter as a row is taken back", async () => {
    const more: readonly Fee[] = [...FEES, ["Di", 50]];
    const summed = (fees: readonly Fee[]): Uint8Array => book({ S: [["Boat", "Fee"], ...fees], Sum: [[{ f: `SUM(S!B2:B${fees.length + 1})`, v: sum(fees) }]] });
    const kept = await joined(summed(more), summed(more.slice(1)), summed([["Ann", 25], ...more.slice(1)]));
    expect(await formulasOf(kept.file, "Sum")).toEqual(["A1 =SUM(S!B2:B5) 145"]);
    const back = await joined(summed(more), summed(FEES), summed(more));
    expect(await formulasOf(back.file, "Sum")).toEqual(["A1 =SUM(S!B2:B4) 90"]);
  });

  it("a formula that reads changes of both sides and gets no time has no value, and says why", async () => {
    const both = { base: totalled(FEES), theirs: totalled([["Ann", 21], ...FEES.slice(1)]), now: totalled([...FEES.slice(0, 2), ["Cy", 41]]) };
    const [none, all] = [await join(both, { author: "Ann Teal", limitMs: 0 }), await join(both, { author: "Ann Teal", limitMs: Infinity })];
    if (!none.ok || none.format !== "workbook" || !all.ok) throw new Error("not joined");
    expect(await formulasOf(none.file)).toEqual(["B5 =SUM(B2:B4) null"]);
    expect(none.notes).toMatchObject([{ code: "deadline", said: expect.stringMatching(/^One formula .* has no value/u) }]);
    expect(all.notes).toEqual([]);
    expect(await formulasOf(all.file)).toEqual(["B5 =SUM(B2:B4) 92"]);
  });

  it("a sum whose text a script left as it was while it put a row in reads that row, whatever the other side typed", async () => {
    const summed = (fees: readonly Fee[]): Uint8Array => book({ S: [["Boat", "Fee"], ...fees], Sum: [[{ f: "SUM(S!B2:B40)", v: sum(fees) }]] });
    const r = await joined(summed(FEES), summed([["Ann", 25], ...FEES.slice(1)]), summed([["Di", 7], ...FEES]));
    expect(await formulasOf(r.file, "Sum")).toEqual(["A1 =SUM(S!B2:B40) 102"]);
  });

  it("a sum on another sheet counts a row put in above the last one while the other side takes that one out", async () => {
    const summed = (fees: readonly Fee[]): Uint8Array => book({ S: [["Boat", "Fee"], ...fees], Sum: [[{ f: `SUM(S!B2:B${fees.length + 1})`, v: sum(fees) }]] });
    const [fewer, more] = [summed(FEES.slice(0, 2)), summed([...FEES.slice(0, 2), ["Punt", 100], ...FEES.slice(2)])];
    for (const [theirs, now] of [[fewer, more], [more, fewer]] as const) {
      const r = await joined(summed(FEES), theirs, now);
      const [said] = await formulasOf(r.file, "Sum");
      expect(said).toMatch(/^A1 =SUM\(S!B2:B[45]\) 150$/u);
    }
  });

  it("a sum on another sheet that stands in the row its area begins in counts a row that `now` put under the list", async () => {
    const summed = (fees: readonly Fee[]): Uint8Array => book({ S: [["Boat", "Fee"], ...fees], Sum: [["Fees"], [{ f: `SUM(S!B2:B${fees.length + 1})`, v: sum(fees) }]] });
    // One row less and one more: the text of the sum is what it was.
    const r = await joined(summed(FEES), summed([["Ann", 25], ...FEES.slice(1)]), summed([FEES[0] as Fee, ...FEES.slice(2), ["Punt", 100]]));
    expect((await formulasOf(r.file, "Sum")).at(-1)).toBe(`A2 =SUM(S!B2:B${FEES.length + 1}) ${25 + sum(FEES.slice(2)) + 100}`);
  });
});
