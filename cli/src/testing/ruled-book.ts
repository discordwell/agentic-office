// A workbook of one row of values under its header, ruled with borders for the rows to come, for ao's looks.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { expect } from "vitest";
import { runAo } from "../cli.ts";
import { written } from "./files.ts";

/** The file, saved, its rows 2 to `last` ruled; `area`: the rows its print area takes, null for none. */
export async function ruled(last: number, area: number | null = null): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Skiffs.xlsx");
  const env = { PATH: "" };
  expect((await runAo(["new", file], env)).exit).toBe(0);
  const part = (name: string): string => join(`${file}.ao`, name);
  writeFileSync(part("sheets/Sheet1.md"), "A1: Dinghy\nB1: Winch\nA2: Coracle\nB2: 2\n");
  const [looks, book] = [part("format.md"), part("book.md")];
  writeFileSync(looks, `${readFileSync(looks, "utf8").trimEnd()}\n## Sheet1\nA2:B${last}: border thin\n`);
  const words = area === null ? "" : ` · prints only A1:B${area}`;
  writeFileSync(book, readFileSync(book, "utf8").replace(/^1\. Sheet1.*$/mu, `1. Sheet1 · one page wide${words}`));
  expect((await runAo(["save", file], env)).exit).toBe(0);
  return file;
}
