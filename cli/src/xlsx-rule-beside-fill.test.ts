// A drop-down list or a conditional format on one column stays on that column when a formula is filled down the
// column beside it, in the save that writes the rule or in a later one: a new column of other content does not take
// the rule. A formula filled on under the rule's column still takes it.
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile, shortColumn } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The first worksheet's markup of the workbook on disk. */
function sheetXml(file: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, "/xl/worksheets/sheet1.xml");
  return read?.ok === true ? read.xml.text : "";
}

const sqrefs = (xml: string, element: string): string[] =>
  [...xml.matchAll(new RegExp(`<${element} [^>]*sqref="([^"]+)"`, "gu"))].map((m) => m[1] ?? "");

/** The workbook's only sheet file with `lines` added under it, then saved. */
async function savedWith(file: string, lines: string): Promise<{ exit: number; text: string }> {
  const dir = join(`${file}.ao`, "sheets");
  const sheet = join(dir, readdirSync(dir).find((n) => n.endsWith(".md")) ?? "");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${lines}\n`);
  return runAo(["save", file], NO_RENDERER);
}

describe("a formula filled down the column beside a rule", () => {
  it("leaves a drop-down list written in the same save on its own column", async () => {
    const file = written("Kelp tally.xlsx", new Uint8Array());
    rmSync(file);
    expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
    const format = join(`${file}.ao`, "format.md");
    writeFileSync(
      format,
      readFileSync(format, "utf8").replace(
        /^## Sheet1$/mu,
        "## Sheet1\nvalidation C2:C30: takes one of: Aye, Nay",
      ),
    );
    const saved = await savedWith(file, "A1: Landed\nB1: Creels\nC1: Moored\nD1: Wrack\nD2:D30: =B2*2");
    expect(saved.exit).toBe(0);
    expect(saved.text).toMatch(/a new drop-down list covers \S+!C2:C30/u);
    expect(saved.text).not.toMatch(/now covers/u);
    expect(sqrefs(sheetXml(file), "dataValidation")).toEqual(["C2:C30"]);
  });

  it("leaves a conditional format the workbook holds on its own column", async () => {
    const file = bookFile("Dories.xlsx", [shortColumn(12, 10)]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const saved = await savedWith(file, "D1: Fathoms\nD2:D11: =C2*2");
    expect(saved.exit).toBe(0);
    expect(saved.text).not.toMatch(/now covers/u);
    expect(sqrefs(sheetXml(file), "conditionalFormatting")).toEqual(["C2:C11"]);
  });

  it("still grows the rule over a formula filled on under its column", async () => {
    const file = bookFile("Dories.xlsx", [shortColumn(12, 10)]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const saved = await savedWith(file, "C12:C13: =A12*B12");
    expect(saved.exit).toBe(0);
    expect(saved.text).toMatch(/the conditional format of \S+!C2:C11 now covers \S+!C2:C13/u);
    expect(sqrefs(sheetXml(file), "conditionalFormatting")).toEqual(["C2:C13"]);
  });
});
