// What a value of a list in a text file becomes in the workbook made of it: a number or a day where it reads one way alone, else the words it is.
import { expect, test } from "vitest";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core/opc";
import { readWorkbook } from "@agentic-office/service/core/sml";
import { listBook, readList, readSettings } from "./index.ts";

/** The cells of the second row on, of the workbook made of this list with these settings: numbers as they are, words in quotes. */
function cells(text: string | Uint8Array, words = ""): string[][] {
  const settings = readSettings(words);
  const read = "why" in settings ? null : readList(typeof text === "string" ? new TextEncoder().encode(text) : text, "comma", settings);
  if (read === null) throw new Error(words);
  const opened = openPackage(listBook([{ sheet: "List", read }]), DEFAULT_LIMITS, ["spreadsheet"]);
  const book = opened.ok ? readWorkbook(opened.doc) : null;
  const sheet = book?.ok === true ? book.model.sheets[0]?.cells : undefined;
  return (sheet?.rowNumbers() ?? []).slice(1).map((r) => (sheet?.row(r) ?? []).map((c) => (c.input.kind === "number" ? String(c.input.n) : c.input.kind === "text" ? `'${c.input.s}'` : c.input.kind)));
}

test("codes, long digits, telephone numbers, sizes and formulas stay words, and plain numbers, shares and days are numbers", () => {
  expect(cells('Code,Parcel,Call,Size,Sum,Qty,Price,Share,Seen\n0073,400012345678,+442079460018,1-2,=1+1,"1,250",4.50,12.5%,2026-05-04\n1204,12,02079460019,MAR1,x,3,12.25,7%,2026-05-13 12:00\n')).toEqual([
    ["'0073'", "'400012345678'", "'+442079460018'", "'1-2'", "'=1+1'", "1250", "4.5", "0.125", "46146"], ["'1204'", "'12'", "'02079460019'", "'MAR1'", "'x'", "3", "12.25", "0.07", "46155.5"],
  ]);
});

test("a day or a comma that reads two ways stays words till a setting says which it is, and so does a column that one value does not fit", () => {
  const cases: readonly (readonly [string, string, string[]])[] = [
    ["Sent\n04/05/2026\n13/05/2026\n", "", ["'04/05/2026'", "'13/05/2026'"]], ["Sent\n04/05/2026\n13/05/2026\n", "dates day first", ["46146", "46155"]], ["Sent\n04/05/2026\n05/13/2026\n", "dates day first", ["'04/05/2026'", "'05/13/2026'"]],
    ["Item;Sum\nRope;1,250\n", "decimal comma", ["'Rope'", "1.25"]], ["Item;Sum\nRope;1,250\n", "decimal point", ["'Rope'", "1250"]], ["Item;Sum\nRope;1,250\n", "", ["'Rope'", "'1,250'"]],
    ["Born\n1887-03-04\n2021-02-30\n1999-02-01\n", "", ["'1887-03-04'", "'2021-02-30'", "36192"]],
  ];
  for (const [text, words, now] of cases) expect([words, cells(text, words).flat()]).toEqual([words, now]);
  expect(cells(new Uint8Array(Buffer.from("Artikel;Preis\nSchäkel;1.100,00\n", "latin1")))).toEqual([["'Schäkel'", "1100"]]);
});
