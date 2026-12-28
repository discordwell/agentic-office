// A sheet renamed in book.md takes the lines an insert adds in the same save, their cells, notes and formulas, whichever
// of its two names a formula gives it; and a line the save does not write stands in the sheet's file under its new name.
// Each result is read from the saved file.
import { appendFileSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Lanterns", a count a pier under a header and over its sum, and "Tally", which reads that sum. */
function piers(): XSheet[] {
  const s = new XSheet("Lanterns");
  s.line(1, 1, [{ v: "Pier" }, { v: "Lit" }]);
  s.line(2, 1, [{ v: "Heron" }, { v: 4 }]);
  s.line(3, 1, [{ v: "Osprey" }, { v: 6 }]);
  s.line(4, 1, [{ v: "Plover" }, { v: 9 }]);
  s.line(5, 1, [{ v: "Total" }, { f: "SUM(B2:B4)", v: 19 }]);
  const t = new XSheet("Tally");
  t.line(1, 1, [{ v: "All" }, { f: "Lanterns!B5", v: 19 }]);
  return [s, t];
}

/** The book opened with "Lanterns" renamed "Beacons" in book.md; `sheet` adds lines to a sheet's file, `save` saves. */
async function renamed() {
  const file = bookFile("Piers.xlsx", piers());
  await runAo(["open", file], NO_RENDERER);
  const dir = `${file}.ao`;
  const book = join(dir, "book.md");
  writeFileSync(book, readFileSync(book, "utf8").replace("1. Lanterns", "1. Beacons"));
  const path = (name: string): string => join(dir, "sheets", `${name}.md`);
  return {
    path,
    add: (name: string, ...lines: string[]) => appendFileSync(path(name), `${lines.join("\n")}\n`),
    charts: join(dir, "charts.md"),
    save: () => runAo(["save", file], NO_RENDERER),
    /** The sheet's cells, `A1 Pier`, each formula with its "=", and its notes. */
    cells(name: string): string[] {
      const m = modelOf(new Uint8Array(readFileSync(file)));
      if (typeof m === "string") throw new Error(m);
      const s = m.model.sheets.find((x) => x.name === name);
      return (s?.cells.rowNumbers() ?? []).flatMap((row) =>
        [1, 2, 3, 4].flatMap((col) => {
          const c = s?.cells.get(row, col);
          const v = c?.cached;
          if (c === undefined || v === undefined) return [];
          const value = v?.kind === "text" ? v.s : v?.kind === "number" ? String(v.n) : "";
          const f = c.formula === null || c.formula === undefined ? "" : `=${c.formula.stored} `;
          return value === "" && f === "" ? [] : [`${"ABCD"[col - 1] ?? ""}${row} ${f}${value}`];
        }),
      );
    },
  };
}

it("writes the inserted row's cells and note, and moves a formula that reads the sheet by either name", async () => {
  const b = await renamed();
  b.add("Lanterns", "insert 1 row after 3", "A4: Curlew", "B4: 5", "  note on B4: counted at dusk");
  b.add("Tally", "B2: =Beacons!B4*10", "B3: =Lanterns!B4*100");
  const r = await b.save();
  expect(r.text).not.toContain("not written");
  expect(b.cells("Beacons").slice(6)).toEqual(["A4 Curlew", "B4 5", "A5 Plover", "B5 9", "A6 Total", "B6 =SUM(B2:B5) 24"]);
  expect(b.cells("Tally")).toEqual(["A1 All", "B1 =Beacons!B6 24", "B2 =Beacons!B5*10 90", "B3 =Beacons!B5*100 900"]);
  expect(readFileSync(b.path("Beacons"), "utf8")).toContain("note on B4: counted at dusk");
  expect(r.exit).toBe(0);
});

it("writes an inserted column's cells, and a formula that reads the column by either name, from the renamed file too", async () => {
  const b = await renamed();
  renameSync(b.path("Lanterns"), b.path("Beacons"));
  b.add("Beacons", 'insert 1 column after B · header "Twice" · formula =B2*2', "C5: =SUM(C2:C4)");
  b.add("Tally", "B2: =SUM(Beacons!C2:C4)", "B3: =SUM(Lanterns!C2:C4)*2");
  const r = await b.save();
  expect(b.cells("Beacons").filter((c) => c.startsWith("C"))).toEqual([
    "C1 Twice",
    "C2 =B2*2 8",
    "C3 =B3*2 12",
    "C4 =B4*2 18",
    "C5 =SUM(C2:C4) 38",
  ]);
  expect(b.cells("Tally").slice(2)).toEqual(["B2 =SUM(Beacons!C2:C4) 38", "B3 =SUM(Beacons!C2:C4)*2 76"]);
  expect(r.exit).toBe(0);
});

it("keeps a line it does not write in the sheet's file under the new name, for the next save", async () => {
  const b = await renamed();
  b.add("Lanterns", "insert 1 row after 3", "A4: Curlew", "D2: =DUSKLIGHT(1)", "D3: dim");
  writeFileSync(b.charts, "## Lanterns\nchart: column · values B2:B4 · labels A2:A4 · colour nowhere\n");
  const r = await b.save();
  expect(r.exit).toBe(1);
  expect(b.cells("Beacons")).toContain("A4 Curlew");
  const now = readFileSync(b.path("Beacons"), "utf8");
  expect(now.split("\n")).toContain("D2: =DUSKLIGHT(1)");
  expect(readFileSync(b.charts, "utf8")).toMatch(/^## Beacons\nchart: column · values B2:B4/mu);
  writeFileSync(b.path("Beacons"), now.replace("=DUSKLIGHT(1)", "bright"));
  await b.save();
  expect(b.cells("Beacons")).toContain("D2 bright");
});
