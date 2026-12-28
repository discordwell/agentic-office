// How a sheet prints, said under "How it prints now:" when the save sets its printing, is how the saved file prints:
// rows the same save inserts and fills, with their cells written under the insert line, are counted with their
// values, whatever call of the save set the printing.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { printPagesText } from "@agentic-office/contracts";
import { printPagesOf } from "@agentic-office/service/core/printing";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Bales": a header and 59 bales with their hefts. */
function bales(): Uint8Array {
  const s = new XSheet("Bales");
  s.line(1, 1, [{ v: "Bale" }, { v: "Heft" }]);
  for (let r = 2; r <= 60; r++) s.line(r, 1, [{ v: `bale ${String(r)}` }, { v: r * 3 }]);
  return writeXlsx({ title: "Bales", sheets: [s], names: [], date1904: false });
}

/** How the saved file's sheet prints, in the receipt's words. */
function pagesNow(file: string): string {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  if (s === undefined) throw new Error("no sheet");
  return `${s.name} ${printPagesText(printPagesOf(m.model, s))}`;
}

it("says the saved file's pages when a save sets printing and inserts filled rows", async () => {
  const file = written("Bales.xlsx", bales());
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const before = pagesNow(file);
  const book = join(`${file}.ao`, "book.md");
  const text = readFileSync(book, "utf8");
  expect(text).toMatch(/^1\. Bales$/mu);
  writeFileSync(book, text.replace(/^1\. Bales$/mu, "1. Bales · one page wide · landscape"));
  const sheet = join(`${file}.ao`, "sheets", "Bales.md");
  const rows = Array.from({ length: 80 }, (_, k) => `A${String(61 + k)}: bale ${String(61 + k)}`);
  const lines = ["insert 80 rows after 60", ...rows].join("\n");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${lines}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  const prints = saved.text.split("How it prints now:\n")[1]?.split("\n")[0] ?? "";
  const now = pagesNow(file);
  expect({ exit: saved.exit, moved: now !== before, prints }).toEqual({
    exit: 0,
    moved: true,
    prints: `- ${now}`,
  });
});
