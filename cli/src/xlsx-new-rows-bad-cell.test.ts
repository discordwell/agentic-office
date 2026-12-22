// Rows a run of `+ |` lines inserts, with a cell no save writes among them: the cell waits alone and every other cell
// goes in. A value in a column the same save deletes goes nowhere, and its row goes in without it. A formula of a new
// row reads the cells it names whatever other insert of the save is refused. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Hives": a keeper and the kilos of a hive a row, rows 2 to 6, and their sum in row 7. */
async function hives() {
  const s = new XSheet("Hives");
  s.line(1, 1, [{ v: "Hive" }, { v: "Keeper" }, { v: "Kilos" }]);
  ["Ada", "Ben", "Cleo", "Dov", "Eli"].forEach((n, k) =>
    s.line(k + 2, 1, [{ v: `H${k + 1}` }, { v: n }, { v: 10 * (k + 1) }]),
  );
  s.line(7, 1, [{ v: "Total" }, {}, { f: "SUM(C2:C6)", v: 150 }]);
  const file = bookFile("Hives.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Hives.md");
  return {
    path,
    text: () => readFileSync(path, "utf8"),
    /** `under` puts lines under the row lines of its keys, `end` at the file's end; then the save. */
    async save(under: Readonly<Record<number, readonly string[]>>, end: readonly string[] = []) {
      const lines = readFileSync(path, "utf8").trimEnd().split("\n");
      const out = lines.flatMap((l) => [l, ...(under[Number(/^(\d+) \|/u.exec(l)?.[1] ?? 0)] ?? [])]);
      writeFileSync(path, `${[...out, ...end].join("\n")}\n`);
      return runAo(["save", file], NO_RENDERER);
    },
    /** Each filled cell of a row, "C8 =SUM(C2:C7) 170". */
    row(n: number): string[] {
      const m = modelOf(new Uint8Array(readFileSync(file)));
      if (typeof m === "string") throw new Error(m);
      return (m.model.sheets[0]?.cells.row(n) ?? []).flatMap((c) => {
        const v = c.cached;
        const shown = v?.kind === "text" ? v.s : v?.kind === "number" ? String(v.n) : "";
        const f = c.formula === null ? "" : `=${c.formula.stored} `;
        return shown === "" && f === "" ? [] : [`${"ABCD"[c.at.col - 1] ?? ""}${n} ${f}${shown}`];
      });
    },
  };
}

describe("a run of new rows", () => {
  it.each([
    ["a function Excel lacks", "=NECTAR(2)", /line 8: C6 \(new row\) → =NECTAR\(2\): not written, since Excel has no function NECTAR/u],
    ["a date the calendar lacks", "2031-02-30", /line 8: C6: 2031-02-30: 2031-02-30 is no date/u],
    ["a formula that reads itself", "=C6+1", /line 8: C6 \(new row\) → =C6\+1: not written/u],
  ])("goes in without a cell that holds %s", async (_, bad, says) => {
    const b = await hives();
    const r = await b.save({ 4: ["+ | H6 | Fay | 6", `+ | H7 | Gus | ${bad}`, "+ | H8 | Hal | =C5*2"] });
    expect(r.exit).toBe(1);
    expect(r.text).toMatch(says);
    expect([b.row(5), b.row(6), b.row(7), b.row(8)]).toEqual([
      ["A5 H6", "B5 Fay", "C5 6"],
      ["A6 H7", "B6 Gus"],
      ["A7 H8", "B7 Hal", "C7 =C5*2 12"],
      ["A8 H4", "B8 Dov", "C8 40"],
    ]);
    expect(b.row(10)).toEqual(["A10 Total", "C10 =SUM(C2:C9) 168"]);
  });

  it("goes in without a formula that names a row the save deletes, which the receipt quotes whole", async () => {
    const b = await hives();
    writeFileSync(b.path, b.text().replace(/^2 \|.*\n/mu, ""));
    const r = await b.save({ 4: ["+ | H6 | Fay | 6", "+ | H7 | Gus | =C2*2"] });
    expect(r.text).toMatch(/line 7: C6: =C2\*2: C2 in =C2\*2 names row 2 \("H1"\) as laid out, which this save deletes, so the row goes in without it/u);
    expect([b.row(4), b.row(5)]).toEqual([["A4 H6", "B4 Fay", "C4 6"], ["A5 H7", "B5 Gus"]]);
  });
});

it("a new row goes in without its value in a column the save deletes, and the receipt says so", async () => {
  const b = await hives();
  const r = await b.save({ 4: ["+ | H6 | Fay | 6"] }, ["delete column B"]);
  expect(r.text).toMatch(/line 7: B5: Fay: column B is one this save deletes, so the row goes in without it/u);
  expect([b.row(5), b.row(8)]).toEqual([["A5 H6", "B5 6"], ["A8 Total", "B8 =SUM(B2:B7) 156"]]);
});

describe("a new row's formula beside an insert the save cannot make", () => {
  it.each([
    ["a `+ |` line", { 2: ["+ | H6 | Fay | =NECTAR(2)"], 4: ["+ | H7 | Gus | =C6*2"] }, []],
    ["an insert line", { 4: ["+ | H7 | Gus | =C6*2"] }, ["insert 20000 rows after 2", "A3: H6"]],
  ])("reads the cells it names: %s", async (_, under, end) => {
    const b = await hives();
    const r = await b.save(under, end);
    expect(r.exit).toBe(1);
    expect([b.row(5), b.row(7)]).toEqual([
      ["A5 H7", "B5 Gus", "C5 =C7*2 100"],
      ["A7 H5", "B7 Eli", "C7 50"],
    ]);
    expect(r.text).not.toMatch(/saved as =C(?:8|\d{5})/u);
  });
});
