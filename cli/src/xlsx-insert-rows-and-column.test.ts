// Rows and a column with a formula put into one table by one save: the column's formula stands in every data row as the
// save leaves them, the new ones too, each reading its own row, also where the rows go in above the table; a range line
// written down the new column takes in the rows put in among its own. Every value is read from the saved file.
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

const TOOLS: [string, number, number][] = [
  ["Rasp", 4, 2],
  ["Chisel", 6, 3],
  ["Mallet", 2, 5],
  ["Gimlet", 9, 1],
  ["Froe", 3, 4],
];

/** Sheet "Toolrack": a header in row `head`, a tool a row with its pieces, price and cost, and with `total` their sum. */
function toolrack(head: number, total: boolean): XSheet {
  const s = new XSheet("Toolrack");
  if (head > 1) s.line(1, 1, [{ v: "Kept by the bench" }]);
  s.line(head, 1, ["Implement", "Pieces", "Price", "Cost"].map((v) => ({ v, s: { font: { bold: true } } })));
  TOOLS.forEach(([tool, n, price], k) => {
    const r = head + 1 + k;
    s.line(r, 1, [{ v: tool }, { v: n }, { v: price }, { f: `B${r}*C${r}`, v: n * price }]);
  });
  const last = head + TOOLS.length;
  if (total) s.line(last + 1, 1, [{ v: "Total" }, null, null, { f: `SUM(D${head + 1}:D${last})`, v: 57 }]);
  return s;
}

/** The sheet with its rows an Excel table, "Rack_1". */
function excelTable(): XSheet {
  const s = toolrack(1, false);
  const columns = ["Implement", "Pieces", "Price", "Cost"].map((name) => ({ name }));
  s.tables.push({ name: "Rack_1", ref: "A1:D6", totals: false, columns });
  return s;
}

const sheetOf = (file: string): string => join(`${file}.ao`, "sheets/Toolrack.md");

/** The book opened, `lines` put under the line of its sheet's file that starts with a key of `under` or at its end, and saved. */
async function saved(
  sheet: XSheet,
  under: Readonly<Record<string, readonly string[]>>,
  ...end: readonly string[]
): Promise<{ file: string; exit: number; text: string }> {
  const file = bookFile("Toolrack.xlsx", [sheet]);
  await runAo(["open", file], NO_RENDERER);
  const lines = readFileSync(sheetOf(file), "utf8").trimEnd().split("\n");
  for (const at of Object.keys(under)) expect(lines.some((l) => l.startsWith(at))).toBe(true);
  const put = lines.flatMap((l) => [l, ...(Object.entries(under).find(([at]) => l.startsWith(at))?.[1] ?? [])]);
  writeFileSync(sheetOf(file), `${[...put, ...end].join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  return { file, exit: r.exit, text: r.text };
}

/** A column of the saved sheet from its header down: each cell's formula as stored with its value, or its value. */
function column(file: string, letter: string, from = 1): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const col = letter.charCodeAt(0) - 64;
  const last = s?.cells.rowNumbers().at(-1) ?? 0;
  return Array.from({ length: last - from + 1 }, (_, k) => {
    const c = s?.cells.get(from + k, col);
    const v = c?.cached;
    const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
    return c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
  });
}

const PUT = ["insert 2 rows after 4", "A5: Adze", "B5: 7", "C5: 2", "A6: Awl", "B6: 8", "C6: 3"];
const TWOFOLD = 'insert 1 column after C · header "Twofold" · formula =C2*2';

/** The new column down the table with two rows put in after its third. */
const FULL = [
  "Twofold",
  "=C2*2 → 4",
  "=C3*2 → 6",
  "=C4*2 → 10",
  "=C5*2 → 4",
  "=C6*2 → 6",
  "=C7*2 → 2",
  "=C8*2 → 8",
  "",
];

describe("a column with a formula inserted in the save that inserts rows in its table", () => {
  it("holds the formula in the new rows and in every row under them", async () => {
    const { file, exit } = await saved(toolrack(1, true), { "4 | Mallet": PUT }, TWOFOLD);
    expect(exit).toBe(0);
    expect(column(file, "D")).toEqual(FULL);
    expect(column(file, "E").at(-1)).toBe("=SUM(E2:E8) → 95");
  });

  it("does so beside `+ |` rows", async () => {
    const plus = ["+ | Adze | 7 | 2", "+ | Awl | 8 | 3"];
    const { file, exit } = await saved(toolrack(1, true), { "4 | Mallet": plus }, TWOFOLD);
    expect(exit).toBe(0);
    expect(column(file, "D")).toEqual(FULL);
  });

  it("does so in an Excel table", async () => {
    const { file, exit } = await saved(excelTable(), { "4 | Mallet": PUT }, TWOFOLD);
    expect(exit).toBe(0);
    expect(column(file, "D")).toEqual(FULL.slice(0, -1));
  });

  it("takes in a row put in right under the header and one right under the last row", async () => {
    const { file, exit } = await saved(
      toolrack(1, true),
      {
        "1 | Implement": ["insert 1 row after 1", "2 | Adze | 7 | 2"],
        "6 | Froe": ["insert 1 row after 6", "7 | Awl | 8 | 3"],
      },
      TWOFOLD,
    );
    expect(exit).toBe(0);
    expect(column(file, "A").slice(1)).toEqual(["Adze", "Rasp", "Chisel", "Mallet", "Gimlet", "Froe", "Awl", "Total"]);
    expect(column(file, "D").slice(1)).toEqual([
      "=C2*2 → 4",
      "=C3*2 → 4",
      "=C4*2 → 6",
      "=C5*2 → 10",
      "=C6*2 → 2",
      "=C7*2 → 8",
      "=C8*2 → 6",
      "",
    ]);
  });

  it("reads its own row where the rows go in above the table", async () => {
    const { file, exit, text } = await saved(
      toolrack(5, false),
      {},
      "insert 1 row after 3",
      'insert 1 column after B · header "Twofold" · formula =B6*2',
    );
    expect(exit).toBe(0);
    expect(text).not.toContain("show an error");
    expect(column(file, "C", 6)).toEqual([
      "Twofold",
      "=B7*2 → 8",
      "=B8*2 → 12",
      "=B9*2 → 4",
      "=B10*2 → 18",
      "=B11*2 → 6",
    ]);
  });
});

describe("a range line down a new column in the save that inserts rows among its own", () => {
  const added = 'insert 1 column after C · header "Twofold"';

  it("fills the new rows too, by the rows the folder shows and by those the save leaves", async () => {
    for (const range of ["D2:D6", "D2:D8"]) {
      const { file, exit, text } = await saved(toolrack(1, true), { "4 | Mallet": PUT }, added, `${range}: =C2*2`);
      expect(exit).toBe(0);
      expect(column(file, "D")).toEqual(FULL);
      expect(text).toContain(`${range} (new column) filled with =C2*2, the rows inserted among them too`);
    }
  });

  it("counts them where each row adds to the one above it", async () => {
    const lines = [added, "D2: =C2", "D3:D6: =D2+C3"];
    const { file, exit } = await saved(toolrack(1, true), { "4 | Mallet": PUT }, ...lines);
    expect(exit).toBe(0);
    expect(column(file, "D").slice(1)).toEqual([
      "=C2 → 2",
      "=D2+C3 → 5",
      "=D3+C4 → 10",
      "=D4+C5 → 12",
      "=D5+C6 → 15",
      "=D6+C7 → 16",
      "=D7+C8 → 20",
      "",
    ]);
  });

  it("that ends above a new last row leaves that row's cell empty, and the receipt names it", async () => {
    const last = { "6 | Froe": ["insert 1 row after 6", "7 | Awl | 8 | 3"] };
    const { file, text } = await saved(toolrack(1, true), last, added, "D2:D6: =C2*2");
    expect(column(file, "D").slice(-3)).toEqual(["=C6*2 → 8", "", ""]);
    expect(text).toContain('Toolrack row 7, which this save wrote, leaves D7 ("Twofold") empty');
  });
});
