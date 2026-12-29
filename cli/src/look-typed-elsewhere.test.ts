// A look typed round words as Word's folder writes one, [words]{colour 808080}, in a workbook's cell, which takes none, is
// refused with where the look goes, so its signs never stand in the cell; kept as signs, it is text.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const GREY = "{colour 808080}";

it("a look typed in a workbook's cell is refused, and is text after a leading '", async () => {
  const file = written("the gates.xlsx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], { PATH: "" })).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8")}\nA1: [north]${GREY}\nA2: '[south]${GREY}\n`);
  const { exit, text } = await runAo(["save", file], { PATH: "" });
  expect(exit).toBe(1);
  expect(text).toContain("the cell's look on a line of format.md, as `A1: color 808080`");
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  const read = opened.ok ? partXml(opened.doc, "/xl/sharedStrings.xml") : undefined;
  const strings = read?.ok === true ? read.xml.text : "";
  expect(strings).not.toContain("[north]");
  expect(strings).toContain(`[south]${GREY}`);
  expect(readFileSync(sheet, "utf8")).toContain(`A2: '[south]${GREY}`);
});
