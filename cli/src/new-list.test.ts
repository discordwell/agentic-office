// ao new <list.csv> --from "<book.xlsx> · sheet <name>": a sheet as a list, its values in full, read back from the
// file, with what a list cannot hold and what Excel would change named, and each line of the receipt working as written.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { berthSheet, stockBook, stockSheet } from "./testing/stock-book.ts";

afterEach(removeCopies);

const ENV = { PATH: "" };
const beside = (file: string, name: string): string => join(dirname(file), name);
const textOf = (file: string): string => new TextDecoder("utf-8", { ignoreBOM: true }).decode(readFileSync(file));

/** The arguments of the line after `before`, as a shell reads its double and single quotes. */
function lineIn(text: string, before: string): string[] {
  const line = /ao (new .+?)(?:\.$|\.? and |, |$)/mu.exec(text.slice(text.indexOf(before) + before.length));
  return [...(line?.[1] ?? "").matchAll(/"([^"]*)"|'([^']*)'|(\S+)/gu)].map((m) => m[1] ?? m[2] ?? m[3] ?? "");
}

describe("ao new of a list from a workbook's sheet", () => {
  it("writes each value in full, a day in the one form read one way, a code as it shows, in UTF-8 with its mark", async () => {
    const book = stockBook([stockSheet()]);
    const file = beside(book, "stock.csv");
    const said = await runAo(["new", file, "--from", book], ENV);
    expect(said.exit).toBe(0);
    expect(textOf(file)).toBe(
      [
        "\uFEFFCode,Item,Price,In all,Cost,Share,Seen,Size,Bin",
        '0073,"Shackle, 1/2"" bow",4.5,5625,1.25,0.125,2026-05-04,1-2,0042',
        '0074,"Rope,\n40 m",1234.5678,3703.7034,900,0.07,2026-05-05 09:00,Large,0007',
        "0075,Café sign,0.3,#DIV/0!,,,,=A1,",
        "",
      ].join("\r\n"),
    );
    expect(said.text).toContain('Made stock.csv from sheet "Stock" of store.xlsx: 4 rows and 9 columns, A1:I4, as UTF-8 with the mark Excel reads it by, cut at commas.');
    expect(said.text).toContain("All 32 values were read back from it and are the sheet's.");
    expect(said.text).toContain('- Written in full and plain: Price (column C) "4.5" where the sheet shows "£4.50", In all (column D) "5625" where the sheet shows "5,625"');
    expect(said.text).toContain('Excel changes some words by itself when it opens the list: Code (column A) "0073" to 73, Size (column H) "1-2" into a date and Bin (column I) "0042" to 42; H4 "=A1", worked out as a formula. They stay');
    expect(said.text).toContain("- 1 cell holds an error, written as it stands: D4 #DIV/0!.");
    expect(said.text).toContain("- Not in it, as a list holds values alone: 3 formulas (their values are); number formats, colours and widths.");
  });

  it("writes what the cells show by the line its receipt gives, and a workbook made of the list keeps its codes", async () => {
    const book = stockBook([stockSheet()]);
    const file = beside(book, "stock.csv");
    const first = await runAo(["new", file, "--from", book], ENV);
    const shown = await runAo(lineIn(first.text, "To write what the sheet shows: "), ENV);
    expect(shown.exit).toBe(0);
    expect(textOf(beside(book, "stock 2.csv"))).toContain('0073,"Shackle, 1/2"" bow",£4.50,"5,625",1.25,12.5%,4 May 2026,1-2,0042');
    expect(shown.text).toContain('- Written as the cells show them: Price (column C) "£4.50" where the cell holds "4.5"');
    const back = await runAo(lineIn(first.text, "in a workbook by "), ENV);
    expect(back.exit).toBe(0);
    expect(back.text).toContain('- Code (column A) is words: "0073" would lose its first zeros as a number.');
  });

  it("asks which sheet of several, takes it by its name, and leaves a title above the table out as it says", async () => {
    const hidden = stockSheet();
    hidden.state = "hidden";
    const several = stockBook([stockSheet(), berthSheet()]);
    const file = beside(several, "berths.csv");
    const asked = await runAo(["new", file, "--from", several], ENV);
    expect(asked.exit).toBe(2);
    expect(asked.text).toBe(`ao: a list holds one sheet, and store.xlsx has 2 with values: "Stock", "Berths". Name one: ao new "${file}" --from "${several} · sheet Stock". Nothing was made.`);
    expect(existsSync(file)).toBe(false);
    const made = await runAo(["new", file, "--from", `${several} · sheet "berths"`], ENV);
    expect(textOf(file)).toBe("\uFEFFBerths at Skelder,,\r\n,,\r\nBerth,Depth,Open for\r\nNorth,3.2,37:30\r\nSouth,4,09:00\r\n");
    expect(made.text).toContain("Merged cells hold their value in the first alone, and the rest are empty: B1:D1.");
    expect(made.text).toContain('number formats, colours and widths; the sheet "Stock".');
    const cut = await runAo(lineIn(made.text, "reads its first row as the header. Without: "), ENV);
    expect(cut.exit).toBe(0);
    expect(textOf(beside(several, "berths 2.csv"))).toBe("\uFEFFBerth,Depth,Open for\r\nNorth,3.2,37:30\r\nSouth,4,09:00\r\n");
    expect((await runAo(["new", beside(several, "x.csv"), "--from", `${several} · sheet Quay`], ENV)).text).toContain('store.xlsx has no sheet "Quay" with values; it has "Stock", "Berths". Nothing was made.');
    const one = stockBook([hidden, berthSheet()]);
    const alone = await runAo(["new", beside(one, "one.csv"), "--from", one], ENV);
    expect(alone.text).toContain('from sheet "Berths" of store.xlsx');
    expect(alone.text).toContain('the sheet "Stock" (hidden).');
  });

  it("names what the sheet hides, and leaves it out by the line it gives", async () => {
    const book = stockBook([stockSheet(true)]);
    const file = beside(book, "stock.csv");
    const said = await runAo(["new", file, "--from", book], ENV);
    expect(said.text).toContain("- The sheet hides column E and row 3, and the list holds them, so whoever gets it reads them.");
    const without = await runAo(lineIn(said.text, "To leave them out: "), ENV);
    expect(without.exit).toBe(0);
    expect(textOf(beside(book, "stock 2.csv")).split("\r\n")).toEqual([
      "\uFEFFCode,Item,Price,In all,Share,Seen,Size,Bin",
      '0073,"Shackle, 1/2"" bow",4.5,5625,0.125,2026-05-04,1-2,0042',
      "0075,Café sign,0.3,#DIV/0!,,,=A1,",
      "",
    ]);
    expect(without.text).toContain("- Left out, as the sheet hides them: column E and row 3.");
    expect(without.text).toContain(`To write what the sheet shows: ao new "${beside(book, "stock 3.csv")}" --from "${book} · without hidden · as shown".`);
  });

  it.each([
    ["list.tsv", "", "North\t3.2\t37:30"],
    ["list.csv", " · semicolon", "North;3.2;37:30"],
    ["list.csv", " · decimal comma", "North;3,2;37:30"],
  ])("cuts %s%s where it is asked to", async (name, setting, line) => {
    const book = stockBook([berthSheet()]);
    const file = beside(book, name);
    expect((await runAo(["new", file, "--from", `${book} · cells B3:D5${setting}`], ENV)).exit).toBe(0);
    expect(textOf(file).split("\r\n")[1]).toBe(line);
  });

  it("names a formula whose value the file does not hold, and edits of the folder no save took", async () => {
    const sheet = new XSheet("Sums");
    sheet.line(1, 1, [{ v: "Item" }, { v: "Twice" }]);
    sheet.line(2, 1, [{ v: "Rope" }, { f: "2*3" }]);
    const book = stockBook([sheet]);
    const said = await runAo(["new", beside(book, "sums.csv"), "--from", book], ENV);
    expect(said.text).toContain("- 1 formula has no value in the file, and is empty in the list: B2.");
    expect((await runAo(["open", book], ENV)).exit).toBe(0);
    const page = join(`${book}.ao`, "sheets", "Sums.md");
    writeFileSync(page, readFileSync(page, "utf8").replace("Rope", "Tarp"));
    const again = await runAo(["new", beside(book, "sums 2.csv"), "--from", book], ENV);
    expect(again.text).toContain("- store.xlsx.ao holds edits no save took, sheets/Sums.md: the list is of store.xlsx as it was last saved.");
  });

  it("refuses what it cannot make a list of, each with what to do", async () => {
    const book = stockBook([stockSheet()]);
    const file = beside(book, "a.csv");
    const why = async (...from: string[]): Promise<string> => {
      const said = await runAo(["new", file, "--from", ...from], ENV);
      expect([said.exit, existsSync(file)]).toEqual([2, false]);
      return said.text;
    };
    expect(await why(`${book} · as printed`)).toContain('store.xlsx: "as printed" is no setting of a list made of a sheet. After the workbook\'s name and a · write one or more of: sheet <name> · cells A4:F40 · as shown · without hidden');
    expect(await why(`${book} · cells K1:L9`)).toContain('sheet "Stock" of store.xlsx holds no value in the cells asked for');
    expect(await why(book, book)).toContain("a list holds one sheet of one workbook: give one after --from, not 2");
    expect(await why(written("notes.docx", new Uint8Array([1])))).toContain("a list is made of a workbook's sheet, and notes.docx is no workbook (.xlsx)");
    const old = written("store.ods", new Uint8Array([1]));
    expect(await why(old)).toContain(`store.ods is an OpenDocument spreadsheet: make a workbook from it first, ao new "${beside(old, "store.xlsx")}" --from "${old}", and the list from that`);
    expect(await why(written("torn.xlsx", new Uint8Array([1, 2, 3])))).toContain("torn.xlsx cannot be read as a workbook");
    writeFileSync(file, "kept");
    expect((await runAo(["new", file, "--from", book], ENV)).text).toContain("is there already");
    expect(readFileSync(file, "utf8")).toBe("kept");
  });
});
