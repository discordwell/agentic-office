// TEXT with a code that dresses Excel's digit codes in a currency sign or words stores the text Excel shows: the sign
// or words where the code puts them, the digits rounded as Excel rounds them, and a minus before it all for a negative
// that does not round to zero. A code TEXT still stores nothing for is named in the receipt, with a form that stores.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

/** Each formula, the value it reads in A1:A5, and the text Excel shows for it. */
const CASES: readonly [string, string][] = [
  ['=TEXT(A1,"$#,##0")', "$1,235"],
  ['="Total "&TEXT(A1,"$#,##0.00")', "Total $1,234.50"],
  ['=TEXT(A2,"$#,##0.00")', "-$56.25"],
  ['=TEXT(A1,"€#,##0.00")', "€1,234.50"],
  ['=TEXT(A1,"#,##0 ""kg""")', "1,235 kg"],
  ['=TEXT(A1,"\\$#,##0")', "$1,235"],
  ['=TEXT(A1,"[$£-809]#,##0.00")', "£1,234.50"],
  ['=TEXT(A3,"$0.0%")', "$4.3%"],
  ['=TEXT(A4,"$0.00")', "$0.00"],
  ['=TEXT(A5,"$0")', "$3"],
];

/** Sheet "Sums": A1 1234.5, A2 -56.25, A3 0.0425, A4 -0.004, A5 2.5. */
function sums(): XSheet {
  const s = new XSheet("Sums");
  [1234.5, -56.25, 0.0425, -0.004, 2.5].forEach((v, k) => s.put(k + 1, 1, { v }));
  return s;
}

/** The workbook opened, `lines` added to its sheet file, saved: the receipt and column B's stored texts. */
async function saved(lines: readonly string[]): Promise<{ receipt: string; texts: string[] }> {
  const file = bookFile("Sums.xlsx", [sums()]);
  await runAo(["open", file], { PATH: "" });
  const path = join(`${file}.ao`, "sheets/Sums.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  const r = await runAo(["save", file], { PATH: "" });
  expect(r.exit).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const texts = lines.map((_, k) => {
    const v = s?.cells.get(k + 1, 2)?.cached;
    return v?.kind === "text" ? v.s : "(none)";
  });
  return { receipt: r.text, texts };
}

describe("TEXT with a currency sign or words in its code", () => {
  it("stores the text Excel shows", async () => {
    const { receipt, texts } = await saved(CASES.map(([f], k) => `B${k + 1}: ${f}`));
    expect(texts).toEqual(CASES.map(([, shown]) => shown));
    expect(receipt).not.toContain("no stored value");
  });

  it("names a code it stores nothing for, with a form that stores", async () => {
    const { receipt, texts } = await saved(['B1: =TEXT(A1,"$#,##0;($#,##0)")']);
    expect(texts).toEqual(["(none)"]);
    expect(receipt).toContain('TEXT with the format code "$#,##0;($#,##0)"');
    expect(receipt).toContain("DOLLAR");
  });
});
