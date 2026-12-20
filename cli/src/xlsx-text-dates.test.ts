// TEXT with a code of a date's parts alone, as "d mmmm yyyy", "dd/mm/yyyy" or "mmm yy", stores the text Excel shows;
// a date code with words in it stores no value, and its advice is a date's, not money's. Read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("stores a date code's text and gives a date's advice for a code it does not work out", async () => {
  const s = new XSheet("Bisque");
  s.put(1, 1, { v: "Glazed from" });
  s.put(1, 2, { v: "2031-03-13" });
  const file = bookFile("Saggars.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Bisque.md");
  const lines = [
    'A2: ="Glazed from "&TEXT(B2,"d mmmm yyyy")',
    "B2: 2031-03-13",
    'C2: =TEXT(B2,"dd/mm/yyyy")',
    'D2: =TEXT(B2,"mmm yy")',
    'E2: =TEXT(B2,"dddd, mmmm d, yyyy")',
    'F2: =TEXT(B2,"d ""of"" mmmm")',
  ];
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const sheet = m.model.sheets[0];
  const texts = [1, 3, 4, 5, 6].map((col) => {
    const c = sheet?.cells.get(2, col)?.cached;
    return c?.kind === "text" ? c.s : "(none)";
  });
  expect(texts).toEqual([
    "Glazed from 13 March 2031",
    "13/03/2031",
    "Mar 31",
    "Thursday, March 13, 2031",
    "(none)",
  ]);
  expect(saved.text).toContain('TEXT with the date code "d ""of"" mmmm"'.replaceAll('""', '"'));
  expect(saved.text).not.toContain("DOLLAR");
});
