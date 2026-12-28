// TEXT with a code of a date's parts alone, as "d mmmm yyyy", "dd/mm/yyyy" or "mmm yy", stores the text Excel shows,
// for a day before 1 March 1900 and an empty cell too; a date code with words in it stores no value, and its advice is
// a date's, not money's. Read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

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

it("stores the text Excel shows for a day before 1 March 1900 and for an empty cell", async () => {
  const s = new XSheet("Bisque");
  s.put(1, 1, { v: "Glazed from" });
  const file = bookFile("Saggars.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Bisque.md");
  const rows: [string, string][] = [
    ["5", "d"],
    ["0", "dd/mm/yyyy"],
    ["60", "d mmmm yyyy"],
    ["59", "dddd d mmm yy"],
    ["32", "ddd dd.mm.yyyy"],
    ["61", "dddd d mmmm yyyy"],
    ["", "dd/mm/yyyy"],
    ["'2031-03-13", "dd/mm/yyyy"],
  ];
  const lines = rows.flatMap(([input, code], k) => [
    ...(input === "" ? [] : [`A${k + 2}: ${input}`]),
    `B${k + 2}: =TEXT(A${k + 2},"${code}")`,
  ]);
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const sheet = m.model.sheets[0];
  const texts = rows.map((_, k) => {
    const c = sheet?.cells.get(k + 2, 2)?.cached;
    return c?.kind === "text" ? c.s : "(none)";
  });
  expect(texts).toEqual([
    "5",
    "00/01/1900",
    "29 February 1900",
    "Tuesday 28 Feb 00",
    "Wed 01.02.1900",
    "Thursday 1 March 1900",
    "00/01/1900",
    "13/03/2031",
  ]);
});
