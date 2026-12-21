// A drop-down list's line under a sheet the same save adds makes the list on that sheet, as the line does on a sheet
// the workbook had: the new sheet holds it as ECMA-376 gives dataValidation type="list", the receipt says the list is
// new, and format.md laid out again keeps its line.
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The markup of a worksheet part of the workbook on disk. */
function partText(file: string, part: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, part);
  return read?.ok === true ? read.xml.text : "";
}

it("makes a list on a sheet the same save adds, says so, and keeps its line", async () => {
  const file = written("Pots.xlsx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const folder = `${file}.ao`;
  const book = join(folder, "book.md");
  writeFileSync(book, `${readFileSync(book, "utf8").trimEnd()}\n2. Kilns\n`);
  writeFileSync(join(folder, "sheets", "Kilns.md"), "A1: Day\nB1: Glaze\nC1: Chipped\n");
  const format = join(folder, "format.md");
  const rule = "validation C2:C50: takes one of: Sound, Chipped";
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n## Kilns\n${rule}\n`);

  const saved = await runAo(["save", file], NO_RENDERER);

  expect(saved.text).not.toMatch(/not written/iu);
  expect(saved.text).toMatch(/drop-down list covers Kilns!C2:C50/u);
  expect(partText(file, "/xl/worksheets/sheet2.xml")).toMatch(
    /<dataValidation type="list"[^>]* sqref="C2:C50"><formula1>"Sound,Chipped"<\/formula1><\/dataValidation>/u,
  );
  expect(readFileSync(format, "utf8")).toMatch(new RegExp(`^## Kilns\\n(?:.*\\n)*?${rule}$`, "mu"));
});
