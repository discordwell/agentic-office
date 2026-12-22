// ao check on a workbook that a program saved again: a table whose style it dropped, and LibreOffice's words for an
// error typed where a formula or a value was, and cells in a serif it put in; and nothing of a table that never had a style or whose rows the change
// filled itself, or of a list of such words.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { editedPart } from "./testing/book-part.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

async function findings(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const FEES = ["=B2/C2", "=B3/C3", "=B4/C4"];
/** Sheet "Punts": table Fleet of three punts, its last column as `fees` gives it; its style taken out where not `styled`. */
function punts({ fees = FEES, styled = true, fill = false }: { readonly fees?: readonly string[]; readonly styled?: boolean; readonly fill?: boolean } = {}): string {
  const s = new XSheet("Punts");
  s.cols.push({ min: 1, max: 4, width: 14 });
  s.line(1, 1, ["Punt", "Fee", "Outings", "Each"].map((v) => ({ v })));
  for (const [k, name] of ["Quince", "Damson", "Bullace"].entries()) {
    const each = fees[k] ?? "";
    const look = fill ? { s: { fill: "DDE8D0" } } : {};
    s.line(k + 2, 1, [{ v: name, ...look }, { v: 12 + k, ...look }, { v: 4, ...look }, each.startsWith("=") ? { f: each.slice(1), v: (12 + k) / 4, ...look } : { v: each, ...look }]);
  }
  s.tables.push({ name: "Fleet", ref: "A1:D4", totals: false, columns: ["Punt", "Fee", "Outings", "Each"].map((name) => ({ name })) });
  const file = bookFile("Punts.xlsx", [s]);
  const plain = (xml: string): string => xml.replace(/<tableStyleInfo [^>]*>/u, "");
  if (!styled) writeFileSync(file, editedPart(new Uint8Array(readFileSync(file)), "xl/tables/table1.xml", plain));
  return file;
}

it("names a table that lost its style, with how to give it again", async () => {
  expect(await findings(punts({ styled: false }), punts())).toEqual([
    '- table "Fleet" on sheet "Punts": has lost its style, TableStyleMedium2, so Excel shows it without that style\'s colours, stripes and lines. Give it that style (openpyxl: ws.tables["Fleet"].tableStyleInfo); LibreOffice drops it as it saves, so do this after its last save.',
  ]);
});

it("says nothing of a table that keeps its style, never had one, or whose rows the change filled", async () => {
  expect(await findings(punts(), punts())).toEqual([]);
  expect(await findings(punts({ styled: false }), punts({ styled: false }))).toEqual([]);
  expect(await findings(punts({ styled: false, fill: true }), punts())).toEqual([]);
});

it("names LibreOffice's words for an error typed where a formula was, and where no old file is known", async () => {
  const now = punts({ fees: ["Err:502", FEES[1] ?? "", "Err:522"] });
  expect(await findings(now, punts())).toEqual([
    '- sheet "Punts", D2 and D4: show Err:502, Err:522, LibreOffice\'s words for an error, typed as text where a value belongs. Write the formulas there, `=B2/C2` in D2 and `=B4/C4` in D4, mended where they give an error.',
  ]);
  expect(await findings(now)).toEqual([expect.stringContaining('sheet "Punts", D2 and D4: show Err:502, Err:522, ')]);
});

it("says nothing of such words that stood there before, or of a list of them", async () => {
  const listed = punts({ fees: ["Err:502", "Err:508", "Err:522"] });
  expect(await findings(listed)).toEqual([]);
  expect(await findings(punts({ fees: ["Err:502", "3", "4"] }), punts({ fees: ["Err:502", "3", "4"] }))).toEqual([]);
});

it("names cells in the serif LibreOffice gives a font of no name, unless they had it before", async () => {
  const styled = (font: string): string => {
    const s = new XSheet("Moorings");
    s.line(1, 1, [{ v: "Punt", s: { font: { bold: true } } }, { v: "Fee", s: { font: { bold: true } } }]);
    for (const [k, name] of ["Quince", "Damson", "Bullace"].entries()) s.line(k + 2, 1, [{ v: name }, { v: 12 + k }]);
    const file = bookFile("Moorings.xlsx", [s]);
    writeFileSync(file, editedPart(new Uint8Array(readFileSync(file)), "xl/styles.xml", (xml) => xml.replaceAll(/<font><b\/><sz val="11"\/>.*?<\/font>/gu, `<font><b/><sz val="11"/>${font}</font>`)));
    return file;
  };
  const chosen = '<name val="Cambria"/><family val="1"/>';
  const put = '<name val="Cambria"/><family val="0"/><charset val="1"/>';
  expect(await findings(styled(put), styled('<name val="Calibri"/>'))).toEqual([
    '- sheet "Moorings", A1 to B1: show in Cambria, a serif, where the workbook is in Calibri: LibreOffice saves it so where a script set a font and named no typeface. Set Calibri on them, and name it in each font you set (openpyxl: Font(name="Calibri", bold=True)).',
  ]);
  expect(await findings(styled(""), styled('<name val="Calibri"/>'))).toEqual([expect.stringContaining('sheet "Moorings", A1 to B1: have a font with no typeface named, and LibreOffice shows them in a serif where the workbook is in Calibri.')]);
  expect(await findings(styled(put), styled(put))).toEqual([]);
  expect(await findings(styled(chosen), styled('<name val="Calibri"/>'))).toEqual([]);
});
