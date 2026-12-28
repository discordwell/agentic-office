// A formula typed in a new row's line is in the numbers its own lines use: its own row's number is the new row, and
// every other reference is a row as the folder shows it. Once saved, each reference points at the cells it named,
// with one insert, with two (the formula in the upper new row and in the lower), and with a row deleted above. Where
// a reference could also mean other cells, the receipt says which it took.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const TOOLS: [string, number][] = [
  ["Mallet", 4],
  ["Chisel", 2],
  ["Rasp", 1],
  ["Gouge", 5],
  ["Awl", 8],
  ["Vise", 7],
];

/** Sheet "Kit": a tool a row with how many are held, and their sum under them in row 8. */
function kit(): XSheet {
  const s = new XSheet("Kit");
  s.line(1, 1, [{ v: "Item" }, { v: "Held" }]);
  TOOLS.forEach(([tool, n], k) => s.line(k + 2, 1, [{ v: tool }, { v: n }]));
  s.line(8, 1, [{ v: "All" }, { f: "SUM(B2:B7)", v: 27 }]);
  return s;
}

const sheetOf = (file: string): string => join(`${file}.ao`, "sheets", "Kit.md");

/** Each row of the saved sheet: its cells' values, a formula as stored with its value. */
function rowsOf(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return (s?.cells.rowNumbers() ?? []).map((row) =>
    [...(s?.cells.row(row) ?? [])]
      .map((c) => {
        const v = c.cached;
        const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
        return c.formula === null ? shown : `=${c.formula.stored} → ${shown}`;
      })
      .join(" | "),
  );
}

/** The book opened, each run of lines put right under its row line, and `edit` made after. */
async function opened(
  name: string,
  runs: Readonly<Record<string, readonly string[]>>,
  edit: (lines: string[]) => string[] = (ls) => ls,
): Promise<string> {
  const file = bookFile(`${name}.xlsx`, [kit()]);
  await runAo(["open", file], NO_RENDERER);
  const lines = readFileSync(sheetOf(file), "utf8").trimEnd().split("\n");
  for (const row of Object.keys(runs)) expect(lines).toContain(row);
  const added = lines.flatMap((l) => [l, ...(runs[l] ?? [])]);
  writeFileSync(sheetOf(file), `${edit(added).join("\n")}\n`);
  return file;
}

/** The second save's first line, and whether a fresh copy of the saved file opens to the folder the save left. */
async function settled(file: string): Promise<{ again: string; same: boolean }> {
  const again = (await runAo(["save", file], NO_RENDERER)).text;
  const copy = copied(file, "fresh.xlsx");
  await runAo(["open", copy], NO_RENDERER);
  const same = readFileSync(sheetOf(copy), "utf8") === readFileSync(sheetOf(file), "utf8");
  return { again: again.split("\n")[0] ?? "", same };
}

const CHISEL = "3 | Chisel | 2";
const RASP = "4 | Rasp | 1";
const GOUGE = "5 | Gouge | 5";
const MALLET = "2 | Mallet | 4";

/** A new row under `insert 1 row after <after>`, named <n> by its lines, reading its own row, one above, one below, the sum. */
const auger = (after: number, below: number, sum: number): string[] => {
  const n = after + 1;
  return [
    `insert 1 row after ${after}`,
    `A${n}: Auger`,
    `B${n}: 3`,
    `C${n}: =B${n}*10`,
    `D${n}: =B${after}*10`,
    `E${n}: =B${below}*10`,
    `F${n}: =B${sum}-B${n}`,
  ];
};

describe("a formula typed in a new row's line", () => {
  it("with one insert: reads its own row, the row above, a row below and the sum", async () => {
    const file = await opened("Kit1", { [CHISEL]: auger(3, 5, 8) });
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(rowsOf(file)).toEqual([
      "Item | Held",
      "Mallet | 4",
      "Chisel | 2",
      "Auger | 3 | =B4*10 → 30 | =B3*10 → 20 | =B6*10 → 50 | =B9-B4 → 27",
      "Rasp | 1",
      "Gouge | 5",
      "Awl | 8",
      "Vise | 7",
      "All | =SUM(B2:B8) → 30",
    ]);
  });

  it("with two inserts: each new row reads its own row and the rows the folder shows, in the upper and the lower", async () => {
    const lower = [
      "insert 1 row after 5",
      "A6: Froe",
      "B6: 9",
      "C6: =B6*10",
      "D6: =B5*10",
      "E6: =B7*10",
      "F6: =B8-B6",
      "G6: =B4*10",
    ];
    const file = await opened("Kit2", { [CHISEL]: auger(3, 7, 8), [GOUGE]: lower });
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(rowsOf(file)).toEqual([
      "Item | Held",
      "Mallet | 4",
      "Chisel | 2",
      "Auger | 3 | =B4*10 → 30 | =B3*10 → 20 | =B9*10 → 70 | =B10-B4 → 36",
      "Rasp | 1",
      "Gouge | 5",
      "Froe | 9 | =B7*10 → 90 | =B6*10 → 50 | =B9*10 → 70 | =B10-B7 → 30 | =B5*10 → 10",
      "Awl | 8",
      "Vise | 7",
      "All | =SUM(B2:B9) → 39",
    ]);
    expect(await settled(file)).toEqual({
      again: expect.stringContaining("Nothing to save"),
      same: true,
    });
  });

  for (const [form, edit] of [
    ["its row line removed", (ls: string[]) => ls.filter((l) => l !== MALLET)],
    ["a delete line", (ls: string[]) => [...ls, "delete row 2"]],
  ] as const)
    it(`with a row deleted above by ${form}: reads the rows it named`, async () => {
      const file = await opened("Kit3", { [RASP]: auger(4, 6, 8) }, edit);
      const saved = await runAo(["save", file], NO_RENDERER);
      expect(saved.exit).toBe(0);
      expect(rowsOf(file)).toEqual([
        "Item | Held",
        "Chisel | 2",
        "Rasp | 1",
        "Auger | 3 | =B4*10 → 30 | =B3*10 → 10 | =B6*10 → 80 | =B8-B4 → 23",
        "Gouge | 5",
        "Awl | 8",
        "Vise | 7",
        "All | =SUM(B2:B7) → 26",
      ]);
    });

  it("that names a row the same save deletes is named not written, and the rest of the new row is written", async () => {
    const run = ["insert 1 row after 4", "A5: Auger", "B5: 3", "C5: =B2*10", "D5: =B3*10"];
    const file = await opened("Kit5", { [RASP]: run }, (ls) => ls.filter((l) => l !== MALLET));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(rowsOf(file)[3]).toBe("Auger | 3 | =B2*10 → 20");
    expect(saved.text).toContain(
      'C5 (new row) → =B2*10: not written, since B2 in =B2*10 names row 2 ("Mallet") as laid out, which this save deletes',
    );
  });

  it("says which cells a reference read where it could also mean others, and what to write for those", async () => {
    const lower = ["insert 1 row after 5", "A6: Froe", "B6: 9", "C6: =B6*10", "G6: =B4*10", "H6: =B2*10"];
    const file = await opened("Kit4", { [CHISEL]: ["insert 1 row after 3", "A4: Auger"], [GOUGE]: lower });
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain(
      'C6: =B6*10, reads row 6 in B6 as the new row (saved as =B7*10 in C7), not as row 6 as laid out ("Awl"), now row 8; for that, write `C7: =B8*10` once saved',
    );
    expect(saved.text).toContain(
      'G6: =B4*10, reads row 4 in B4 as laid out ("Rasp"), now row 5 (saved as =B5*10 in G7), not as the new row of `insert 1 row after 3`; for that, write `G7: =B4*10` once saved',
    );
    expect(saved.text).not.toContain("H6: =B2*10,");
  });
});
