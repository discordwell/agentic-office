// Lines typed in a sheet's file as a grid is typed anywhere else, read as the cells they mean: bars, column letters, signs of Markdown and HTML.
import { afterEach, expect, test } from "vitest";
import { cells, type Plain } from "../../../calls/src/testing/folder.ts";
import { made, type Rows } from "../../../calls/src/testing/sheets.ts";
import { removeCopies } from "../testing/files.ts";
import { saved, type Saved } from "../testing/receipt.ts";

afterEach(removeCopies);
const typed = (lines: readonly string[], rows: Rows = []): Promise<Saved> => saved(made({ Sheet1: rows }), { "sheets/Sheet1.md": (l) => [...l, ...lines] });

test("cells between bars are cells side by side after an address, down a range, on a row's own line and on none", async () => {
  const cases: readonly (readonly [readonly string[], Record<string, Plain>])[] = [
    [["A1: Creel | Whelks | Cost", "A2: North | 10 | =B2*20"], { A1: "Creel", B1: "Whelks", C1: "Cost", A2: "North", B2: 10, C2: "=B2*20" }],
    [["B2:D2: Creel | Whelks | Cost", "B3:B5: North | South | East"], { B2: "Creel", C2: "Whelks", D2: "Cost", B3: "North", B4: "South", B5: "East" }],
    [["A1 | Creel | Whelks |", "A2: | North | 10 |"], { A1: "Creel", B1: "Whelks", A2: "North", B2: 10 }],
    [['A1: 5 | =A1&" | "&A1 | =A1*2', "A3: Creels \\| Whelks"], { A1: 5, B1: '=A1&" | "&A1', C1: "=A1*2", A3: "Creels | Whelks" }],
    [["A6: Cones | B6: 3 | C6: =B6*2", "A10: Bisque | C11: 7", "A12: 'Cones | B12: 3"], { A6: "Cones", B6: 3, C6: "=B6*2", A10: "Bisque", C11: 7, A12: "Cones | B12: 3" }],
    [["| Creel | Whelks |", "|---|---:|", "| North | 10 |", "South | 5"], { A1: "Creel", B1: "Whelks", A2: "North", B2: 10, A3: "South", B3: 5 }],
    [["  | A | B", "1 | Creel | Whelks", "2 | North | 10"], { A1: "Creel", B1: "Whelks", A2: "North", B2: 10 }],
    [["| | A | B |", "|---|---|---|", "| North | 40 | 50 |"], { B1: "A", C1: "B", A2: "North", B2: 40, C2: 50 }],
  ];
  for (const [lines, expected] of cases) {
    const r = await typed(lines);
    expect(r.exit, r.receipt).toBe(0);
    expect(cells(r)).toEqual(expected);
  }
  const short = await typed(["A1: Creel", "A2:D2: North | 10"]);
  expect([cells(short), short.exit]).toEqual([{ A1: "Creel" }, 1]);
});

test("cells typed at an address of a list change it, beside it and under it, and a row without a number is refused there", async () => {
  const list: Rows = [["Creel", "Whelks", "Cost"], ["North", 4, 12], ["South", 7, 21], ["Middle", 5, 15], ["Outer", 9, 27]];
  const r = await typed(["A3: South quay | 8", "A14: Tally | 9", "F2: seen", "| East | 2 | 6 |"], list);
  expect(cells(r)).toMatchObject({ A3: "South quay", B3: 8, C3: 21, A14: "Tally", B14: 9, F2: "seen", A5: "Outer" });
  expect([r.held("A6"), r.exit]).toEqual([null, 1]);
});

test("↵ is a line break, HTML's signs are what they show and ** is the bold of a cell, each text after a leading '", async () => {
  const r = await typed(["A1: Neap tide ↵ at nine", 'A2: ="Gaffs ↵ " & 4', "A3: Press \\↵ to land", "A4: Salt &amp; sun<br>and rain", "A5: 5", 'A6: =IF(A5&lt;6,"low","high")', "A7: **Total**", "A8: <b>9</b>", "A9: Kelp **only** <i>now</i>", "A10: '**Weed** &amp; <br>", "  note on A1: Ask twice ↵ then leave"]);
  expect(cells(r)).toEqual({ A1: "Neap tide\nat nine", A2: '="Gaffs\n" & 4', A3: "Press ↵ to land", A4: "Salt & sun\nand rain", A5: 5, A6: '=IF(A5<6,"low","high")', A7: "Total", A8: 9, A9: "Kelp only now", A10: "**Weed** &amp; <br>" });
  expect(r.model.sheets[0]?.notes[0]?.text).toBe("Ask twice\nthen leave");
  expect(r.lines("format.md").slice(1)).toEqual(["A7:A8: bold"]);
  expect(r.rows()).toEqual(expect.arrayContaining(["A1: Neap tide\\nat nine", "A3: Press \\↵ to land"]));
});

test("words over a formula lose the arrow left at their end, and a value typed after a formula's arrow is not written", async () => {
  const list: Rows = [["Pots", 30], [{ f: 'CONCAT("Turned: ",B1)', v: "Turned: 30" }], [{ f: "B1*2", v: 60 }]];
  const r = await saved(made({ Sheet1: list }), { "sheets/Sheet1.md": (l) => [...l.map((x) => (x.startsWith("A2:") ? "A2: Pots this week →" : x.replace("→ 60", "→ 70"))), "A4: 'Turn over →"] });
  expect([r.held("A2"), r.held("A3"), r.result("A3"), r.held("A4")]).toEqual(["Pots this week", "=B1*2", 60, "Turn over →"]);
  expect(r.rows()).toEqual(expect.arrayContaining(["A4: 'Turn over →", "A3: =B1*2 → 60"]));
});

test("a cell whose own text holds ↵ or ⍽ keeps it where another line of its sheet is read as cells or as a look", async () => {
  const file = made({ Sheet1: [["Press ↵ to land", "a ⍽ sign", "bar\u00a0x"]] });
  for (const line of ["A6: Salt &amp; sun", "A6: x | y", "A6:B6: bold"]) {
    const r = await saved(file, { "sheets/Sheet1.md": (l) => [...l, line] });
    expect([r.exit, r.held("A1"), r.held("B1"), r.held("C1")]).toEqual([0, "Press ↵ to land", "a ⍽ sign", "bar\u00a0x"]);
  }
});

test("a line of a sheet's file that belongs to another file of the folder is written from there, and the save says where", async () => {
  const list: Rows = [["Punt", "Strakes"], ["Randan", 20.5], ["Sculler", 9]];
  const cases = [["A1:B3: table Punts", "format.md", "A1:B3: table Punts"], ["A1:B1: bold", "format.md", "A1:B1: bold"], ['chart: column "Strakes" · at E2:K15 · categories A2:A3 · series B2:B3 named B1', "charts.md", 'chart 1: column "Strakes"'], ["frozen at A2", "book.md", "frozen at A2"]] as const;
  for (const [line, at, held] of cases) {
    const r = await typed([line], list);
    expect([r.exit, r.receipt.includes(`Read in ${at} `), r.lines(at).filter((l) => l.includes(held)).length, r.lines("sheets/Sheet1.md").includes(line)]).toEqual([0, true, 1, false]);
  }
});
