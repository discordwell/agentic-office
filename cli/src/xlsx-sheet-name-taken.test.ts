// A sheet's name on another sheet's line of book.md. A line that gives a sheet a name another sheet still has is
// refused, naming both and what to write, and neither sheet changes, where the sheet renamed was deleted. A sheet
// given a new name whose old name a new sheet takes in the same save stays with all it held, its looks and the
// formulas that read it, and the new sheet holds its own cells, where the old sheet was written over in place.
import { existsSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const at = (file: string, path: string): string => join(`${file}.ao`, path);
const sheetFile = (file: string, name: string): string => at(file, `sheets/${name}.md`);

/** Sheets "Coots", a count in B1 shown bold and its double in B2, and "Teals", a count, opened; `read`: Teals!B3 reads
 * the count of Coots. */
async function opened(read = false): Promise<string> {
  const coots = new XSheet("Coots");
  coots.line(1, 1, [{ v: "Coots seen" }, { v: 14, s: { font: { bold: true } } }]);
  coots.put(2, 2, { f: "B1*2", v: 28 });
  const teals = new XSheet("Teals");
  teals.line(1, 1, [{ v: "Teals seen" }, { v: 6 }]);
  if (read) teals.put(3, 2, { f: "Coots!B1", v: 14 });
  const file = bookFile("Reedbed.xlsx", [coots, teals]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

function editBook(file: string, change: (text: string) => string): void {
  const book = at(file, "book.md");
  const was = readFileSync(book, "utf8");
  const now = change(was);
  expect(now).not.toBe(was);
  writeFileSync(book, now);
}

/** Each sheet of the saved file, in tab order, as its name and its cells: "B2 =B1*2 28". */
function sheetsOf(file: string): Record<string, string[]> {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return Object.fromEntries(
    m.model.sheets.map((s) => [
      s.name,
      s.cells.rowNumbers().flatMap((r) =>
        s.cells.row(r).flatMap((c) => {
          const v = c.cached;
          const shown = v?.kind === "text" ? v.s : v?.kind === "number" ? String(v.n) : "";
          const f = c.formula === null ? "" : `=${c.formula.stored} `;
          return shown === "" ? [] : [`${"AB"[c.at.col - 1] ?? "?"}${r} ${f}${shown}`];
        }),
      ),
    ]),
  );
}

const COOTS = ["A1 Coots seen", "B1 14", "B2 =B1*2 28"];
const TEALS = ["A1 Teals seen", "B1 6"];

describe("a sheet renamed to a name another sheet has", () => {
  it("is refused, naming both sheets and what to write, and both stay", async () => {
    const file = await opened();
    editBook(file, (t) => t.replace(/^1\. Coots\b/mu, "1. Teals"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(sheetsOf(file)).toEqual({ Coots: COOTS, Teals: TEALS });
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(/book\.md line 2: 1\. Teals.*: gives Coots the name Teals, which another sheet has/u);
    expect(saved.text).toMatch(/write a name no sheet has; or, if the other Teals should go, .*take the line of Teals out, save, and then rename Coots/u);
  });

  it("is refused in another case too, as a workbook's names differ by more than case", async () => {
    const file = await opened();
    editBook(file, (t) => t.replace(/^1\. Coots\b/mu, "1. TEALS"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(sheetsOf(file)).toEqual({ Coots: COOTS, Teals: TEALS });
    expect(saved.text).toMatch(/gives Coots the name Teals, which another sheet has/u);
  });

  it("leaves the other sheet's cells as they are where its file was moved over the other's", async () => {
    const file = await opened();
    editBook(file, (t) => t.replace(/^1\. Coots\b/mu, "1. Teals"));
    renameSync(sheetFile(file, "Coots"), sheetFile(file, "Teals"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(sheetsOf(file)).toEqual({ Coots: COOTS, Teals: TEALS });
    expect(saved.text).toMatch(/sheets\/Teals\.md: it now holds the lines of Coots, moved over those of Teals/u);
  });

  it("takes the name where the other sheet is renamed in the same save", async () => {
    const file = await opened(true);
    editBook(file, (t) => t.replace(/^1\. Coots\b/mu, "1. Teals").replace(/^2\. Teals\b/mu, "2. Geese"));
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(0);
    expect(sheetsOf(file)).toEqual({ Teals: COOTS, Geese: [...TEALS, "B3 =Teals!B1 14"] });
  });
});

describe("a sheet renamed and a new sheet made under its old name in one save", () => {
  const renamed = (t: string): string =>
    `${t.replace(/^1\. Coots\b/mu, "1. Coots 2031").trimEnd()}\n3. Coots\n`;
  const FRESH = "A1: New coots\nB1: 3\n";
  const WANTED = {
    "Coots 2031": COOTS,
    Teals: [...TEALS, "B3 ='Coots 2031'!B1 14"],
    Coots: ["A1 New coots", "B1 3"],
  };

  it("keeps the first with all it held under its new name, its file moved, beside the new one", async () => {
    const file = await opened(true);
    editBook(file, renamed);
    renameSync(sheetFile(file, "Coots"), sheetFile(file, "Coots 2031"));
    writeFileSync(sheetFile(file, "Coots"), FRESH);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(sheetsOf(file)).toEqual(WANTED);
    expect(saved.exit).toBe(0);
    expect(saved.text).toMatch(/Coots renamed Coots 2031/u);
    expect(saved.text).toMatch(/Coots added/u);
    const format = readFileSync(at(file, "format.md"), "utf8");
    expect(format).toMatch(/^## Coots 2031\n(?:(?!##).*\n)*B1: bold$/mu);
  });

  it("does so where only the new sheet's file was written, over the old one's", async () => {
    const file = await opened(true);
    editBook(file, renamed);
    writeFileSync(sheetFile(file, "Coots"), FRESH);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(sheetsOf(file)).toEqual(WANTED);
    expect(readFileSync(sheetFile(file, "Coots 2031"), "utf8")).toMatch(/Coots seen/u);
  });

  it("is one save to undo", async () => {
    const file = await opened(true);
    editBook(file, renamed);
    writeFileSync(sheetFile(file, "Coots"), FRESH);
    await runAo(["save", file], NO_RENDERER);
    expect((await runAo(["undo", file], NO_RENDERER)).exit).toBe(0);
    expect(sheetsOf(file)).toEqual({ Coots: COOTS, Teals: [...TEALS, "B3 =Coots!B1 14"] });
  });

  it("is no rename where a sheet is added above and the lines are numbered again", async () => {
    const file = await opened(true);
    editBook(file, (t) =>
      t.replace(/^1\. Coots\b/mu, "1. Tally\n2. Coots").replace(/^2\. Teals\b/mu, "3. Teals"),
    );
    writeFileSync(sheetFile(file, "Tally"), "A1: Paddlers\nB1: =Coots!B1+Teals!B1\n");
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(sheetsOf(file)).toEqual({ Tally: ["A1 Paddlers", "B1 =Coots!B1+Teals!B1 20"], Coots: COOTS, Teals: [...TEALS, "B3 =Coots!B1 14"] });
    expect(existsSync(sheetFile(file, "Tally"))).toBe(true);
  });
});
