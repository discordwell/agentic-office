// ao new <file.xlsx> --from <list.csv> or .tsv: a workbook made of a list with no other program. Codes, phone numbers
// and dates that read two ways stay the words the list writes; numbers and plain dates are numbers and dates.
import { existsSync, mkdirSync, readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core/opc";
import { readWorkbook } from "@agentic-office/service/core/sml";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** No LibreOffice anywhere. */
const ENV = { PATH: "" };
const utf8 = (s: string): Uint8Array => new TextEncoder().encode(s);
const utf16 = (s: string): Uint8Array => new Uint8Array(Buffer.from(s, "utf16le"));
const beside = (file: string, name: string): string => join(dirname(file), name);

interface Shown {
  readonly value: unknown;
  readonly code: string;
}

/** Each cell of a workbook's sheet by its place: what it holds and its number format's code. */
function cellsOf(file: string, at = 0): Record<string, Shown> {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  const read = opened.ok ? readWorkbook(opened.doc) : null;
  if (read?.ok !== true) throw new Error(`${file} does not open`);
  const sheet = read.model.sheets[at];
  const out: Record<string, Shown> = {};
  for (const r of sheet?.cells.rowNumbers() ?? [])
    for (const c of sheet?.cells.row(r) ?? []) {
      const v = c.input;
      out[`${"ABCDEFGHIJ"[c.at.col - 1] ?? "?"}${r}`] = {
        value: v.kind === "number" ? v.n : v.kind === "text" ? v.s : v.kind === "bool" ? v.b : v.kind,
        code: read.model.styles.xf(c.xf)?.code ?? "General",
      };
    }
  return out;
}
const values = (cells: Record<string, Shown>): Record<string, unknown> => Object.fromEntries(Object.entries(cells).map(([k, c]) => [k, c.value]));

/** What ao says of a workbook made of one list, and the workbook. */
async function madeOf(name: string, bytes: Uint8Array, setting = ""): Promise<{ readonly text: string; readonly exit: number; readonly file: string; readonly source: string }> {
  const source = written(name, bytes);
  const file = beside(source, "made.xlsx");
  const said = await runAo(["new", file, "--from", `${source}${setting}`], ENV);
  return { ...said, file, source };
}

describe("ao new --from a list", () => {
  it("keeps codes, long digits, phone numbers and sizes as words and makes numbers of the rest", async () => {
    const list = [
      "Code,Tracking,Phone,Size,Qty,Price,Share",
      '0073,400012345678,+442079460018,1-2,"1,250",4.50,12.5%',
      "1204,12,02079460019,MAR1,3,12.25,7%",
      "",
    ].join("\r\n");
    const made = await madeOf("stock.csv", utf8(list));
    expect(made.exit).toBe(0);
    const cells = cellsOf(made.file);
    expect(values(cells)).toMatchObject({
      A2: "0073", A3: "1204", B2: "400012345678", B3: "12", C2: "+442079460018", C3: "02079460019", D2: "1-2", D3: "MAR1",
      E2: 1250, E3: 3, F2: 4.5, F3: 12.25, G2: 0.125, G3: 0.07,
    });
    expect([cells["A2"]?.code, cells["E2"]?.code, cells["F2"]?.code, cells["G2"]?.code]).toEqual(["@", "#,##0", "0.00", "0.0%"]);
    expect(made.text).toContain('Made made.xlsx from stock.csv: sheet "stock", 2 rows under the header in row 1, 7 columns, read as UTF-8 cut at commas.');
    expect(made.text).toContain("All 21 cells were read back and hold what the file writes.");
    expect(made.text).toContain('- Code (column A) is words: "0073" would lose its first zeros as a number.');
    expect(made.text).toContain('- Tracking (column B) is words: "400012345678" would show as 4.00012E+11 as a number.');
    expect(existsSync(`${made.file}.ao`)).toBe(true);
  });

  it("makes dates of 2026-05-04 alone, and turns others by the line its receipt gives", async () => {
    const made = await madeOf("sent.csv", utf8("Sent,Seen\n04/05/2026,2026-05-04\n13/05/2026,2026-05-13 09:30\n"));
    expect(values(cellsOf(made.file))).toMatchObject({ A2: "04/05/2026", B2: 46146, B3: 46155 + 9.5 / 24 });
    expect(cellsOf(made.file)["B2"]?.code).toBe("yyyy-mm-dd");
    expect(made.text).toContain('- Sent (column A) is words: 2 dates written as "04/05/2026", and they are all dates only with the day first. To make them dates: ');
    const line = /ao new "([^"]+)" --from "([^"]+)"\./u.exec(made.text);
    const again = await runAo(["new", line?.[1] ?? "", "--from", line?.[2] ?? ""], ENV);
    expect(again.exit).toBe(0);
    const turned = cellsOf(line?.[1] ?? "");
    expect(turned["A2"]).toEqual({ value: 46146, code: "dd/mm/yyyy" });
    expect(turned["A3"]?.value).toBe(46155);
  });

  it("keeps as words, and names, a date before a workbook's first and one no calendar has", async () => {
    const made = await madeOf("born.csv", utf8("Name,Born\nTovrin,1887-03-04\nSkelder,1999-02-01\nBrannoch,2021-02-30\n"));
    expect(values(cellsOf(made.file))).toMatchObject({ B2: "1887-03-04", B3: 36192, B4: "2021-02-30" });
    expect(made.text).toContain('- Born (column B) keeps 2 values written as a date as words, at B2 and B4: a workbook\'s dates begin in 1900, and "1887-03-04" is before that.');
  });

  it("turns no column of dates that one value of it does not fit, and names that value", async () => {
    const made = await madeOf("sent.csv", utf8("Sent\n04/05/2026\n05/13/2026\n"), " · dates day first");
    expect(values(cellsOf(made.file))).toMatchObject({ A2: "04/05/2026", A3: "05/13/2026" });
    expect(made.text).toContain('Sent (column A) is words: A3 "05/13/2026" is no date in that order, so none was turned.');
  });

  it("reads a list cut at semicolons with a comma before the decimals, in Windows-1252", async () => {
    const list = "Artikel;Menge;Preis\r\nSchäkel;1.250;4,50\r\nPlane;3;1.100,00\r\n";
    const made = await madeOf("lager.csv", new Uint8Array(Buffer.from(list, "latin1")));
    expect(values(cellsOf(made.file))).toEqual({ A1: "Artikel", B1: "Menge", C1: "Preis", A2: "Schäkel", B2: 1250, C2: 4.5, A3: "Plane", B3: 3, C3: 1100 });
    expect(made.text).toContain('read as Windows-1252 (it writes "Schäkel") cut at semicolons');
  });

  it("leaves 1,250 words where nothing tells what its comma is, and reads it as a person says", async () => {
    const made = await madeOf("two.csv", utf8("Item;Amount\nRope;1,250\n"));
    expect(cellsOf(made.file)["B2"]?.value).toBe("1,250");
    expect(made.text).toContain('Amount (column B) keeps 1 value such as "1,250" as words, since the file does not tell whether a comma or a point marks the decimals.');
    for (const [setting, n] of [["decimal comma", 1.25], ["decimal point", 1250]] as const)
      expect(cellsOf((await madeOf("two.csv", utf8("Item;Amount\nRope;1,250\n"), ` · ${setting}`)).file)["B2"]?.value).toBe(n);
  });

  it.each([
    ["UTF-8 with its mark", new Uint8Array([0xef, 0xbb, 0xbf, ...utf8("Name\tHours\nTovrín\t07:30\n")]), "UTF-8"],
    ["UTF-16 with its mark", new Uint8Array([0xff, 0xfe, ...utf16("Name\tHours\nTovrín\t07:30\n")]), "UTF-16"],
    ["UTF-16 without", utf16("Name\tHours\nTovrín\t07:30\n"), "UTF-16"],
  ])("reads tabs in %s", async (_, bytes, as) => {
    const made = await madeOf("hours.tsv", bytes);
    const cells = cellsOf(made.file);
    expect(values(cells)).toEqual({ A1: "Name", B1: "Hours", A2: "Tovrín", B2: 7.5 / 24 });
    expect(cells["B2"]?.code).toBe("h:mm");
    expect(made.text).toContain(`read as ${as} cut at tabs`);
  });

  it("keeps separators, line breaks and quotes that stand in quotes, and makes no formula", async () => {
    const made = await madeOf("notes.csv", utf8('Item,Note\r\n"Shackle, ""D""","Two\r\nlines"\r\n"=1+1","=""0073"""\r\n'));
    expect(values(cellsOf(made.file))).toEqual({ A1: "Item", B1: "Note", A2: 'Shackle, "D"', B2: "Two\nlines", A3: "=1+1", B3: "0073" });
    expect(made.text).toContain("- 1 value beginning with = is words, no formula: A3.");
  });

  it("names a row with a value too many, a quote nothing closes, and words in a column of numbers", async () => {
    const made = await madeOf("odd.csv", utf8('sep=;\nItem;Qty\nRope;3\nTarp;dry;4\n"Coil;5\nHook;x\nCleat;7\nBolt;8\n'));
    expect(made.exit).toBe(0);
    expect(made.text).toContain("Row 3 does not have the 2 values the other rows have");
    expect(made.text).toContain("Row 4: a quote opens there that nothing closes, and was read as part of the value.");
    expect(made.text).toContain("Qty (column B) holds numbers and 2 values that are words, which a sum passes over: B3 and B5.");
    expect(values(cellsOf(made.file))).toMatchObject({ A4: '"Coil', B4: 5, C3: 4 });
  });

  it("holds the header in view, bold, under a title, and leaves a list without one as it is", async () => {
    const parts = (file: string): readonly string[] => {
      const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
      const read = opened.ok ? partXml(opened.doc, "/xl/worksheets/sheet1.xml") : undefined;
      return [read?.ok === true ? read.xml.text : ""];
    };
    const titled = await madeOf("titled.csv", utf8("Stock list,,\n,,\nItem,2024,2025\nRope,12,4\n"));
    expect(titled.text).toContain("1 row under the header in row 3, 3 columns");
    expect(parts(titled.file)[0]).toContain('<pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/>');
    const bare = await madeOf("bare.csv", utf8("Skelder,3\nBrannoch,4\n"));
    expect(bare.text).toContain('sheet "bare", 2 rows, with no header, 2 columns');
    expect(parts(bare.file)[0]).not.toContain("<pane");
    const said = await madeOf("names.csv", utf8("Skelder\nBrannoch\n"), " · no header");
    expect(said.text).toContain("2 rows, with no header, 1 column");
  });

  it("makes a sheet of each of several lists, each named after its file", async () => {
    const first = written("low water.csv", utf8("Berth,Least\nSkelder,3.2\n"));
    const second = written("codes.tsv", utf8("Code\n0073\n"));
    const file = beside(first, "both.xlsx");
    const said = await runAo(["new", file, "--from", first, second], ENV);
    expect(said.exit).toBe(0);
    expect(said.text).toContain('Made both.xlsx from low water.csv: sheet "low water", 1 row');
    expect(said.text).toContain('From codes.tsv: sheet "codes", 1 row');
    expect(values(cellsOf(file, 1))).toEqual({ A1: "Code", A2: "0073" });
  });

  it("reads a list under a workbook's old name, as many programs save one", async () => {
    const source = written("export.xls", utf16("Code\tQty\n0073\t12\n"));
    const file = beside(source, "export.xlsx");
    const said = await runAo(["new", file, "--from", source], ENV);
    expect(said.exit).toBe(0);
    expect(values(cellsOf(file))).toEqual({ A1: "Code", B1: "Qty", A2: "0073", B2: 12 });
  });

  it("refuses a setting it does not have, a file that is no text, an empty one, a name that is taken and a folder", async () => {
    const list = utf8("Item,Qty\nRope,3\n");
    const wrong = await madeOf("a.csv", list, " · dates american");
    expect(wrong.exit).toBe(2);
    expect(wrong.text).toContain('"dates american" is no setting of a list. After the file\'s name and a · write one or more of: comma · semicolon · tab');
    expect((await madeOf("b.csv", new Uint8Array([0x50, 0x4b, 3, 4, 0, 0, 0, 0, 0xff, 0]))).text).toContain("b.csv is no list in plain text, though its name says so");
    expect((await madeOf("c.csv", utf8("\n\n"))).text).toBe("ao: c.csv is empty. Nothing was made.");
    const source = written("d.csv", list);
    const taken = written("d.xlsx", list);
    expect((await runAo(["new", taken, "--from", source], ENV)).text).toContain("is there already");
    const folder = `${dirname(source)}/kept.csv`;
    mkdirSync(folder);
    expect(await runAo(["new", beside(source, "e.xlsx"), "--from", folder], ENV)).toEqual({ exit: 2, text: `ao: ${folder} is a folder, and --from takes files. Nothing was made.` });
  });

  it("ao open of a list gives the line that makes a workbook, and the line works as written", async () => {
    const source = written("stock.csv", utf8("Item,Qty\nRope,3\n"));
    const said = await runAo(["open", source], ENV);
    expect(said.exit).toBe(2);
    expect(said.text).toContain("stock.csv is a list in plain text, which ao does not lay out or change. Make a workbook from it");
    const line = /ao (new) "([^"]+)" (--from) "([^"]+)"$/u.exec(said.text);
    expect((await runAo(line?.slice(1) ?? [], ENV)).exit).toBe(0);
    expect(existsSync(beside(source, "stock.xlsx"))).toBe(true);
  });
});
