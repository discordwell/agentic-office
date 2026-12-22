// ao new <file.xlsx> --from <old.xls> or .ods: LibreOffice makes the workbook, and ao holds every cell of both files
// against each other with readers of its own. testing/from-old/tides.fods holds, by hand, three sheets, one of them
// hidden, 39 filled cells of which 9 are formulas, a note, a chart, a picture, a text box of 3 words and a name.
import { existsSync, readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCanned);
afterEach(removeCopies);

const OLD = fileURLToPath(new URL("./testing/from-old/", import.meta.url));
const old = (name: string): Uint8Array => new Uint8Array(readFileSync(join(OLD, name)));
const today = (): Uint8Array => old("tides.xlsx");
const beside = (file: string, name: string): string => join(dirname(file), name);
const TIDES = "xl/worksheets/sheet1.xml";

/** What `ao new "a.xlsx" --from <name>` says where LibreOffice makes `made` of it. */
async function madeAs(name: string, made: Uint8Array): Promise<{ readonly exit: number; readonly text: string }> {
  const source = written(name, old(name));
  return runAo(["new", beside(source, "a.xlsx"), "--from", source], cannedSoffice([made], "xlsx").env);
}

describe("ao new --from an old workbook", () => {
  it.each(["tides.xls", "tides.ods"])("makes a workbook of %s and holds every cell of both files against each other", async (name) => {
    const source = written(name, old(name));
    const soffice = cannedSoffice([today()], "xlsx");
    const made = beside(source, "tides new.xlsx");
    const said = await runAo(["new", made, "--from", source], soffice.env);
    expect(said.text).toContain(`Made tides new.xlsx from ${name} with LibreOffice 24.2. ${name} is as it was.`);
    expect(said.text).toContain(
      "Counted in both files and the same: 3 sheets, 39 cells, 9 formulas with what they show, 1 note, 1 picture, 1 chart, 3 words in text boxes and shapes, 1 name.",
    );
    expect(said.exit).toBe(0);
    expect(said.text).toContain("Not compared: how each formula is written, number formats");
    expect(existsSync(`${made}.ao`)).toBe(true);
    expect(new Uint8Array(readFileSync(source))).toEqual(old(name));
    expect(soffice.sent()).toEqual([old(name)]);
  });

  it("names a cell that holds another value, a formula that works out to another and one that is a plain value now", async () => {
    const other = withPart(
      withPart(withPart(today(), TIDES, "<v>2.75</v>", "<v>2.57</v>"), TIDES, "<v>4.6</v>", "<v>4.4</v>"),
      TIDES,
      '<f aca="false">MAX(B2:B4)</f>',
      "",
    );
    const said = await madeAs("tides.xls", other);
    expect(said.exit).toBe(1);
    expect(said.text).toContain("Not the same in a.xlsx:");
    expect(said.text).toContain("- 1 cell holds another value: Tides!B3 2.75, now 2.57");
    expect(said.text).toContain("- 1 formula works out to another value: Tides!D2 4.6, now 4.4");
    expect(said.text).toContain("- 1 formula is a plain value now: Tides!B5");
    expect(said.text).toContain("Counted in both files and the same: 3 sheets, 36 of 39 cells, 1 note");
  });

  it("names a sheet that is missing, one that came out of hiding, and the notes, drawings and names that are gone", async () => {
    const bare = withPart(today(), "xl/workbook.xml", '<sheet name="Old" sheetId="3" state="hidden"', '<sheet name="Old" sheetId="3" state="visible"');
    const shown = await madeAs("tides.ods", bare);
    expect(shown.text).toContain('- its hidden sheet "Old" is shown now');
    const few = new XSheet("Tides");
    few.line(1, 1, [{ v: "Berth" }]);
    const said = await madeAs("tides.ods", new Uint8Array(readFileSync(bookFile("few.xlsx", [few]))));
    expect(said.exit).toBe(1);
    expect(said.text).toContain('- its sheet "Low water", with 8 cells');
    expect(said.text).toContain('- its sheet "Old", with 1 cell');
    expect(said.text).toContain('Tides!B1 "Depth", now empty');
    expect(said.text).toContain("- 1 of its 1 note: on Tides!A2");
    expect(said.text).toContain("- 1 of its 1 picture");
    expect(said.text).toContain("- 1 of its 1 chart");
    expect(said.text).toContain('- 3 words of its text boxes and shapes: "Low water first"');
    expect(said.text).toContain("- 1 of its 1 name: depths");
  });

  it("does not call a formula of today's date changed, nor one that reads it", async () => {
    const later = withPart(today(), TIDES, "<v>46378</v>", "<v>47001</v>");
    const said = await madeAs("tides.xls", later);
    expect(said.exit).toBe(0);
    expect(said.text).toContain(
      "1 formula reads the clock or a chance number, so it shows another value than when the old file was saved: Tides!B6.",
    );
    expect(said.text).not.toContain("Not the same");
  });

  it("refuses a workbook that opens only with a password, by name, with nothing made", async () => {
    const locked = old("tides.xls");
    // The record after the book's first ([MS-XLS] 2.4.117 FilePass) says its records are scrambled.
    const at = Buffer.from(locked).indexOf(Buffer.from([0x09, 0x08, 0x10, 0x00, 0x00, 0x06, 0x05, 0x00]));
    locked.set([0x2f, 0x00], at + 20);
    const source = written("locked.xls", locked);
    const soffice = cannedSoffice([today()], "xlsx");
    const said = await runAo(["new", beside(source, "a.xlsx"), "--from", source], soffice.env);
    expect(said).toEqual({
      exit: 2,
      text: "ao: locked.xls opens only with a password, and ao opens no such file. Nothing was made. Open it in Excel, save a copy without the password, and give ao that copy.",
    });
    expect(soffice.sent()).toEqual([]);
  });

  it("says that macros stay behind", async () => {
    expect((await madeAs("tides.ods", today())).text).toContain("Its macros were not carried over and none was run: the old file keeps them.");
  });

  it("makes no Word file of a workbook, and gives the line that makes a workbook", async () => {
    const source = written("tides.xls", old("tides.xls"));
    const said = await runAo(["new", beside(source, "a.docx"), "--from", source], { PATH: "" });
    expect(said.exit).toBe(2);
    expect(said.text).toContain(`ao makes a workbook (.xlsx) from it: ao new "${beside(source, "tides.xlsx")}" --from "${source}"`);
  });
});

it.each([["open", "tides.xls"], ["save", "tides.ods"], ["look", "tides.xls"]])(
  "ao %s %s gives the line that makes a workbook, and the line works as written",
  async (verb, name) => {
    const source = written(name, old(name));
    const said = await runAo([verb, source], cannedSoffice([today()], "xlsx").env);
    expect(said.exit).toBe(2);
    expect(said.text).not.toContain("\n");
    const line = /ao (new) "([^"]+)" (--from) "([^"]+)"$/u.exec(said.text);
    expect(line?.slice(1)).toEqual(["new", beside(source, "tides.xlsx"), "--from", source]);
    expect((await runAo(line?.slice(1) ?? [], cannedSoffice([today()], "xlsx").env)).exit).toBe(0);
  },
);
