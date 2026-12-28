// A line of book.md whose name is a sheet the workbook has is that sheet, wherever it stands, so moving lines moves
// sheets. A name the workbook lacks renames the sheet whose number it carries when that sheet's name is on no line,
// else it adds a sheet, whose file the same save writes.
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

function sheet(name: string, cells: readonly (string | number)[]): XSheet {
  const s = new XSheet(name);
  cells.forEach((v, k) => s.line(k + 1, 1, [{ v }]));
  return s;
}

/** Each sheet of the saved workbook in tab order, with its column A top down. */
function sheetsOf(file: string): Record<string, string[]> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const out: Record<string, string[]> = {};
  for (const s of m.model.sheets) {
    const col: string[] = [];
    for (const row of s.cells.rowNumbers()) {
      const v = s.cells.get(row, 1)?.cached;
      col.push(v?.kind === "text" ? v.s : v?.kind === "number" ? String(v.n) : "");
    }
    out[s.name] = col;
  }
  return out;
}

/** The workbook opened, book.md's sheet lines replaced by `lines` and the sheet files written, saved: the receipt. */
async function saved(
  file: string,
  lines: readonly string[],
  files: Readonly<Record<string, string>> = {},
): Promise<string> {
  await runAo(["open", file], NO_RENDERER);
  const book = join(`${file}.ao`, "book.md");
  const head = readFileSync(book, "utf8").split("\n")[0] ?? "";
  writeFileSync(book, [head, ...lines, ""].join("\n"));
  for (const [name, text] of Object.entries(files))
    writeFileSync(join(`${file}.ao`, "sheets", `${name}.md`), text);
  const r = await runAo(["save", file], NO_RENDERER);
  return r.text;
}

const orchard = (): string =>
  bookFile("Orchard.xlsx", [sheet("Ledger", ["Crates", 7, 9]), sheet("Rates", ["Rate", 1.5])]);

describe("book.md's lines", () => {
  it("add the sheets listed before the old ones, write their files, and leave the old sheets as they were", async () => {
    const file = orchard();
    const receipt = await saved(file, ["1. Intake", "2. Summary", "3. Ledger", "4. Rates"], {
      Intake: "A1: Picked\nA2: 40\n",
      Summary: "A1: Total\n",
    });
    expect(sheetsOf(file)).toEqual({
      Intake: ["Picked", "40"],
      Summary: ["Total"],
      Ledger: ["Crates", "7", "9"],
      Rates: ["Rate", "1.5"],
    });
    expect(Object.keys(sheetsOf(file))).toEqual(["Intake", "Summary", "Ledger", "Rates"]);
    expect(receipt).toContain("Intake added");
    expect(receipt).toContain("Summary added");
    expect(receipt).not.toContain("renamed");
    expect(receipt).not.toContain("Not written");
  });

  it("move the sheets their names name when the lines change places", async () => {
    const file = orchard();
    const receipt = await saved(file, ["1. Rates", "2. Ledger"]);
    expect(Object.keys(sheetsOf(file))).toEqual(["Rates", "Ledger"]);
    expect(sheetsOf(file)["Ledger"]).toEqual(["Crates", "7", "9"]);
    expect(receipt).not.toContain("Not written");
  });

  it("rename a sheet whose name changed in its place, one or both", async () => {
    const one = orchard();
    await saved(one, ["1. Ledger", "2. Prices"]);
    expect(sheetsOf(one)).toEqual({ Ledger: ["Crates", "7", "9"], Prices: ["Rate", "1.5"] });
    const both = orchard();
    await saved(both, ["1. Boxes", "2. Prices"]);
    expect(sheetsOf(both)).toEqual({ Boxes: ["Crates", "7", "9"], Prices: ["Rate", "1.5"] });
  });

  it("add a new name standing where a kept sheet's number was, keeping that sheet", async () => {
    const file = orchard();
    const receipt = await saved(file, ["1. Ledger", "2. Notes", "3. Rates"], {
      Notes: "A1: Wet week\n",
    });
    expect(sheetsOf(file)).toEqual({
      Ledger: ["Crates", "7", "9"],
      Notes: ["Wet week"],
      Rates: ["Rate", "1.5"],
    });
    expect(receipt).toContain("Notes added");
  });
});
