// A sheet whose every block is written back as cell lines, with rows added above, is the sheet its lines give: a cell
// no line names is emptied, a word goes in where a number was, and the receipt says the sheet was written back whole.
// A file that keeps a block's heading is read as before, its unnamed cells kept. A column whose header the same save
// replaces takes the words its rows give under the new header. Each result is read from the saved file.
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

type Line = [string, number, number];
const EAST: Line[] = [
  ["nettle", 12, 3.5],
  ["comfrey", 8, 2],
  ["comfrey", 3, 0.5],
];
const WEST: Line[] = [
  ["tansy", 5, 1.25],
  ["borage", 9, 3],
  ["chervil", 6, 2],
];

/** Sheet "Garret": a block of herbs with their total at rows 2 to 6, a second one at rows 9 to 13, a line under. */
function garret(): XSheet {
  const s = new XSheet("Garret");
  const block = (top: number, title: string, herbs: Line[]): void => {
    s.put(top - 1, 1, { v: title });
    s.line(top, 1, [{ v: "Herb" }, { v: "Bunches" }, { v: "Ounces" }]);
    herbs.forEach(([h, b, o], k) => s.line(top + 1 + k, 1, [{ v: h }, { v: b }, { v: o }]));
    const [first, last] = [top + 1, top + herbs.length];
    s.line(top + 4, 1, [
      { v: "Total" },
      { f: `SUM(B${first}:B${last})`, v: herbs.reduce((n, h) => n + h[1], 0) },
      { f: `SUM(C${first}:C${last})`, v: herbs.reduce((n, h) => n + h[2], 0) },
    ]);
  };
  block(2, "East bay", EAST);
  block(9, "West bay", WEST);
  s.put(15, 1, { v: "Hung on the north beam" });
  return s;
}

/** A block as cell lines: its title above its header row `top`, its herbs, and its total. */
function cellBlock(top: number, title: string, herbs: Line[]): string[] {
  const last = top + herbs.length;
  return [
    `A${top - 1}: ${title}`,
    `A${top}: Herb`,
    `B${top}: Bunches`,
    `C${top}: Ounces`,
    ...herbs.flatMap(([h, b, o], k) => [`A${top + 1 + k}: ${h}`, `B${top + 1 + k}: ${b}`, `C${top + 1 + k}: ${o}`]),
    `A${last + 1}: Total`,
    `B${last + 1}: =SUM(B${top + 1}:B${last})`,
    `C${last + 1}: =SUM(C${top + 1}:C${last})`,
  ];
}

/** The sheet as cell lines: a herb added to the east bay, and the west bay two rows down. */
const WHOLE = [
  ...cellBlock(2, "East bay", [...EAST, ["hyssop", 4, 1]]),
  ...cellBlock(11, "West bay", WEST),
  "A17: Hung on the north beam",
];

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

/** The cells the lines give, by address. */
const given = (lines: readonly string[]): Record<string, string> =>
  Object.fromEntries(lines.map((l) => l.split(": ") as [string, string]));

/** The book opened, its sheet file made from the laid out text by `edit`, and saved: the receipt, its exit, the file. */
async function savedAfter(edit: (laid: string) => string): Promise<[string, number, string]> {
  const file = bookFile("Herbarium.xlsx", [garret()]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets", "Garret.md");
  const laid = readFileSync(sheet, "utf8");
  expect(laid).toContain("## A2:C6: a row a line");
  expect(laid).toContain("## A9:C13: a row a line");
  writeFileSync(sheet, edit(laid));
  const said = await runAo(["save", file], NO_RENDERER);
  return [said.text, said.exit, file];
}

describe("a sheet written back whole as cell lines", () => {
  it("is the sheet its lines give, said in one line", async () => {
    const [receipt, exit, file] = await savedAfter(() => `${WHOLE.join("\n")}\n`);
    expect(saved(file)).toEqual(given(WHOLE));
    expect(receipt).toContain(
      "sheets/Garret.md: written back whole as cell lines, so the sheet is as they give it: each cell at the address its line names, a cell no line names emptied, and no row moved",
    );
    expect(receipt).not.toMatch(/Not written|keeps? what/u);
    expect(exit).toBe(0);
  });

  it("is read as before while a block's heading and row lines stay", async () => {
    const [receipt, , file] = await savedAfter((laid) => {
      const west = laid.slice(laid.indexOf("A8: West bay"));
      return `${cellBlock(2, "East bay", EAST).join("\n")}\n${west.replace(/^10 \| .*$/mu, "A10: tansy")}`;
    });
    const cells = saved(file);
    expect([cells.A10, cells.B10, cells.C10]).toEqual(["tansy", "5", "1.25"]);
    expect(receipt).toContain('B10 ("5"), C10 ("1.25") keep what they hold');
    expect(receipt).not.toContain("written back whole");
  });
});

describe("a column whose header the save replaces", () => {
  it("takes the words its rows give under the new header", async () => {
    const [receipt, exit, file] = await savedAfter((laid) =>
      laid
        .replace(/^2 \| Herb \| Bunches \| Ounces$/mu, "2 | Herb | Bunches | Part")
        .replace(/^3 \| nettle \| 12 \| 3\.5$/mu, "3 | nettle | 12 | leaf")
        .replace(/^4 \| comfrey \| 8 \| 2$/mu, "4 | comfrey | 8 | root")
        .replace(/^5 \| comfrey \| 3 \| 0\.5$/mu, "5 | comfrey | 3 | flower"),
    );
    const cells = saved(file);
    expect([cells.C2, cells.C3, cells.C4, cells.C5]).toEqual(["Part", "leaf", "root", "flower"]);
    expect(receipt).not.toContain("holds numbers");
    expect(exit).toBe(0);
  });

  it("refuses a word under a header the save keeps", async () => {
    const [receipt, exit] = await savedAfter((laid) =>
      laid.replace(/^3 \| nettle \| 12 \| 3\.5$/mu, "3 | nettle | 12 | leaf"),
    );
    expect(receipt).toContain('column C "Ounces" holds numbers, and the line gave "leaf"');
    expect(exit).toBe(1);
  });
});
