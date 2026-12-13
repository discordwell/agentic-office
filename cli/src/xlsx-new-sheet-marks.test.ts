// A new sheet keeps the book's marks: in a book whose sheets carry one print header or footer alike, such as a
// classification marking, a sheet the save adds takes it, and the receipt says so. Sheets that carry different ones
// give a new sheet none.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import { readWorkbook } from "@agentic-office/service/core/sml";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const MARK = (words: string): string =>
  `<headerFooter><oddHeader>&amp;R&amp;"Aptos"&amp;12 ${words}</oddHeader></headerFooter>`;

/** Sheets "Ledger" and "Shelves", each a small table, each part given the print header of `marks` in turn. */
function shelves(marks: readonly string[]): Uint8Array {
  const sheet = (name: string): XSheet => {
    const s = new XSheet(name);
    s.line(1, 1, [{ v: "Shelf" }, { v: "Jars" }]);
    s.line(2, 1, [{ v: "Top" }, { v: 12 }]);
    s.line(3, 1, [{ v: "Low" }, { v: 30 }]);
    return s;
  };
  const bytes = writeXlsx({
    title: "Pantry",
    sheets: [sheet("Ledger"), sheet("Shelves")],
    names: [],
    date1904: false,
  });
  const o = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  if (!o.ok) throw new Error("the workbook does not open");
  const parts = packageParts(o.doc)
    .map((p) => p.name)
    .filter((n) => /^\/xl\/worksheets\/sheet\d+\.xml$/u.test(n))
    .sort();
  const edits = parts.flatMap((part, i) => {
    const x = partXml(o.doc, part);
    const words = marks[i];
    if (x?.ok !== true || words === undefined) return [];
    return [{ part, text: x.xml.text.replace(/(<pageMargins [^>]*\/>)/u, `$1${MARK(words)}`) }];
  });
  const r = replaceParts(o.doc, edits);
  if (!r.ok) throw new Error("the parts were not replaced");
  return savePackage(r.doc);
}

/** Sheet "Totals" added after the others with one cell, and saved: the receipt and the new sheet's part. */
async function totalsAdded(file: string): Promise<{ receipt: string; part: string }> {
  await runAo(["open", file], NO_RENDERER);
  const book = join(`${file}.ao`, "book.md");
  writeFileSync(book, `${readFileSync(book, "utf8").trimEnd()}\nTotals\n`);
  writeFileSync(join(`${file}.ao`, "sheets", "Totals.md"), "A1: Jars in all\n");
  const receipt = (await runAo(["save", file], NO_RENDERER)).text;
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  const read = o.ok ? readWorkbook(o.doc) : null;
  const s = read?.ok === true ? read.model.sheets.find((x) => x.name === "Totals") : undefined;
  const x = o.ok && s?.part != null ? partXml(o.doc, s.part) : undefined;
  if (x?.ok !== true) throw new Error(`no sheet Totals: ${receipt}`);
  return { receipt, part: x.xml.text };
}

describe("a sheet added to a book whose sheets carry one print header", () => {
  it("prints that header, and the receipt says so", async () => {
    const file = written(
      "Pantry.xlsx",
      shelves(["PRIVATE - PANTRY STAFF", "PRIVATE - PANTRY STAFF"]),
    );
    const { receipt, part } = await totalsAdded(file);
    expect({
      header: /<headerFooter>.*PRIVATE - PANTRY STAFF.*<\/headerFooter>/su.test(part),
      said: /Totals prints the page header and footer the book's sheets carry: "PRIVATE - PANTRY STAFF"/u.test(
        receipt,
      ),
    }).toEqual({ header: true, said: true });
  });
});

describe("a sheet added to a book whose sheets carry different headers", () => {
  it("takes none", async () => {
    const file = written("Pantry.xlsx", shelves(["PRIVATE - PANTRY STAFF", "SHELF LIST"]));
    const { receipt, part } = await totalsAdded(file);
    expect({
      header: part.includes("<headerFooter"),
      said: receipt.includes("page header"),
    }).toEqual({
      header: false,
      said: false,
    });
  });
});
