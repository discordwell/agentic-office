// A block written back as cell lines, its heading gone with its row lines, is written whole by those lines at the
// addresses they give: a row of it that no line names is emptied and stays, so no cell line lands a row above its
// address, and the receipt gives the line that deletes the row. A row line removed under the block's heading still
// deletes its row, as does a block removed whole. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const BREEDS: [string, number][] = [
  ["wemble", 4],
  ["yarrock", 7],
  ["zintel", 2],
  ["dovret", 5],
];

/** Sheet "Hutch": a title, a block of four breeds counted with each one's share of 30 and their sum, a note under it. */
function hutch(): XSheet {
  const s = new XSheet("Hutch");
  s.put(1, 1, { v: "hutch tally" });
  s.line(3, 1, [{ v: "breed" }, { v: "count" }, { v: "share" }]);
  BREEDS.forEach(([name, n], k) =>
    s.line(4 + k, 1, [{ v: name }, { v: n }, { f: `B${4 + k}/30`, v: n / 30 }]),
  );
  s.line(8, 1, [{ v: "sum" }, { f: "SUM(B4:B7)", v: 18 }]);
  s.put(10, 1, { v: "brindle noted" });
  return s;
}

/** The sheet as cell lines, yarrock's row 5 left out, every other cell at its own address. */
const CELL_LINES = [
  "A1: hutch tally",
  "A3: breed",
  "B3: count",
  "C3: share",
  ...BREEDS.flatMap(([name, n], k) =>
    k === 1 ? [] : [`A${4 + k}: ${name}`, `B${4 + k}: ${n}`, `C${4 + k}: =B${4 + k}/30`],
  ),
  "A8: sum",
  "B8: =SUM(B4:B7)",
  "A10: brindle noted",
  "",
].join("\n");

/** Each filled cell of the saved sheet, by address: a value, or a formula as stored. */
function saved(file: string): Record<string, string> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const out: Record<string, string> = {};
  for (const row of s?.cells.rowNumbers() ?? [])
    for (const c of s?.cells.row(row) ?? []) {
      const v = c.cached;
      const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
      if (shown !== "" || c.formula != null)
        out[`${"ABC"[c.at.col - 1] ?? "?"}${row}`] = c.formula == null ? shown : `=${c.formula.stored}`;
    }
  return out;
}

/** The book opened, its sheet file made from the laid out text by `edit`, and saved: the receipt and the file. */
async function savedAfter(edit: (laid: string) => string): Promise<[string, string]> {
  const file = bookFile("Hutch.xlsx", [hutch()]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets", "Hutch.md");
  const laid = readFileSync(sheet, "utf8");
  expect(laid).toContain("## A3:C8: a row a line");
  expect(laid).toContain("5 | yarrock | 7 | → ");
  writeFileSync(sheet, edit(laid));
  return [(await runAo(["save", file], NO_RENDERER)).text, file];
}

describe("a row left out of a block written back as cell lines", () => {
  it("is emptied and kept, and every cell line lands at the address it gives", async () => {
    const [receipt, file] = await savedAfter(() => CELL_LINES);
    expect(saved(file)).toEqual({
      A1: "hutch tally",
      A3: "breed",
      B3: "count",
      C3: "share",
      A4: "wemble",
      B4: "4",
      C4: "=B4/30",
      A6: "zintel",
      B6: "2",
      C6: "=B6/30",
      A7: "dovret",
      B7: "5",
      C7: "=B7/30",
      A8: "sum",
      B8: "=SUM(B4:B7)",
      A10: "brindle noted",
    });
    expect(receipt).not.toContain("row 5 deleted");
    expect(receipt).toContain(
      "row 5 is emptied, not deleted, as cell lines now write the block A3:C8 and none names it",
    );
    expect(receipt).toContain("to delete it, write `delete rows 5`");
  });

  it("is deleted when the block's heading is still in the file", async () => {
    const [receipt, file] = await savedAfter((laid) => laid.replace(/^5 \| yarrock .*\n/mu, ""));
    expect(receipt).toContain("row 5 deleted");
    const cells = saved(file);
    expect([cells.A5, cells.A7, cells.B7, cells.A9]).toEqual(["zintel", "sum", "=SUM(B4:B6)", "brindle noted"]);
  });

  it("is deleted with its block when the block is removed whole and no cell line names its rows", async () => {
    const [receipt, file] = await savedAfter((laid) =>
      laid.replace(/^## A3:C8:.*\n(?:(?:\d+ \||[A-Z]+\d+:[A-Z]+\d+:).*\n)+/mu, ""),
    );
    expect(receipt).toContain("rows 3 to 8 deleted");
    const cells = saved(file);
    expect([cells.A1, cells.A3, cells.A4]).toEqual(["hutch tally", undefined, "brindle noted"]);
  });
});
