// A row inserted right under a block's header is the block's first data row: its formula column takes the formula
// the rows below all hold, and the total under the block counts it, by an insert line or a `+ |` line. Each result is
// read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Saggar": a glost a row with its cones and in C each one's firings, =B*3, then a total row; with `fmt`, B
 * and C of the data rows show it. */
function saggar(fmt?: string): XSheet {
  const s = new XSheet("Saggar");
  const shown = fmt === undefined ? {} : { s: { numFmt: fmt } };
  s.line(1, 1, ["Glost", "Cones", "Firings"].map((v) => ({ v })));
  const rows: [string, number][] = [
    ["celadon", 2],
    ["tenmoku", 4],
    ["shino", 1],
    ["raku", 3],
  ];
  rows.forEach(([glost, n], k) =>
    s.line(k + 2, 1, [{ v: glost }, { v: n, ...shown }, { f: `B${k + 2}*3`, v: n * 3, ...shown }]),
  );
  s.line(6, 1, [{ v: "Total" }, { f: "SUM(B2:B5)", v: 10 }, { f: "SUM(C2:C5)", v: 30 }]);
  return s;
}

/** Rows 2 and 7 as saved: each cell's value, or its formula as stored with its value. */
function saved(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [2, 7].map((row) =>
    [1, 2, 3]
      .map((col) => {
        const c = s?.cells.get(row, col);
        const v = c?.cached;
        const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
        return c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
      })
      .join(" | "),
  );
}

it.each([
  ["an insert line", "insert 1 row after 1\nA2: bisque\nB2: 5"],
  ["a `+ |` line", "+ | bisque | 5"],
])("fills the formula column of a row inserted under the header by %s and totals it", async (_, add) => {
  const file = bookFile("Saggar.xlsx", [saggar()]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets/Saggar.md");
  const was = readFileSync(sheet, "utf8");
  expect(was).toMatch(/^1 \| Glost \| Cones \| Firings\n/mu);
  writeFileSync(sheet, was.replace(/^(1 \| Glost .*\n)/mu, `$1${add}\n`));
  const r = await runAo(["save", file], NO_RENDERER);
  expect({ exit: r.exit, empty: r.text.includes("left empty"), rows: saved(file) }).toEqual({
    exit: 0,
    empty: false,
    rows: ["bisque | 5 | =B2*3 → 15", "Total | =SUM(B2:B6) → 15 | =SUM(C2:C6) → 45"],
  });
});

it("gives the new row's cells the number format the data rows below show, not the header's", async () => {
  const file = bookFile("Saggar.xlsx", [saggar("0.00")]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets/Saggar.md");
  writeFileSync(sheet, readFileSync(sheet, "utf8").replace(/^(1 \| Glost .*\n)/mu, "$1+ | bisque | 5\n"));
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const code = (row: number, col: number): string | undefined => {
    const xf = s?.cells.get(row, col)?.xf;
    return xf === undefined ? undefined : m.model.styles.classOf(xf)?.numberFormat.code;
  };
  expect([code(2, 2), code(2, 3), code(3, 3)]).toEqual(["0.00", "0.00", "0.00"]);
});
