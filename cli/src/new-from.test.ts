// What ao says of the files ao new makes from others: its help names each kind of source, and a refusal the sources
// a new file of that name takes, so the next command is right.
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { aoServer } from "./mcp.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ENV = { PATH: "" };

it("the help and ao mcp's new name every old file, list and sheet a new file is made of", async () => {
  const { text } = await runAo([], ENV);
  const lines = text.split("\n").filter((l) => l.includes("ao new"));
  const { service, close } = aoServer(ENV);
  const tool = service.tools.find((t) => t.name === "new")?.description ?? "";
  for (const ending of [".doc", ".rtf", ".odt", ".xls", ".ods", ".ppt", ".odp", ".csv", ".tsv"]) {
    expect(lines.some((l) => l.includes(ending))).toBe(true);
    expect(tool).toContain(ending);
  }
  expect(lines.some((l) => l.includes('ao new <list.csv> --from "<file.xlsx> · sheet <name>"'))).toBe(true);
  await close();
});

it("a refusal says what a new file of that name is made of", async () => {
  const words = written("notes.txt", new Uint8Array([65]));
  const made = (name: string): string => join(dirname(words), name);
  expect(await runAo(["new", made("a.xlsx"), "--from", words], ENV)).toEqual({
    exit: 2,
    text: `ao: --from makes a Word file (.docx) from Word files, a PDF, .doc, .rtf or .odt, a workbook (.xlsx) from a PDF's tables, an .xls, .ods, .csv or .tsv, a deck (.pptx) from a .ppt or .odp, a list (.csv) from a workbook's sheet, or a PDF (.pdf) from PDFs, pictures, Word files, workbooks and decks: ${made("a.xlsx")} from ${words} is none of these`,
  });
  expect(await runAo(["new", made("a.csv")], ENV)).toEqual({
    exit: 2,
    text: `ao: a list is made of a workbook's sheet: ao new "${made("a.csv")}" --from "<book.xlsx> · sheet <name>"`,
  });
});
