// TEXT of a small number typed into the formula, =TEXT(1,"000") or =TEXT(0.25,"0%"), stores the text Excel shows for
// it. It stored no value, and the receipt gave as the reason a date before 1900-03-01, where no date stands. A typed
// day of those weeks, =TEXT(5,"d mmm yyyy"), stores Excel's text as the same day in a cell does. Read from the file.
import { appendFileSync, readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("stores the text of a small number typed into TEXT", async () => {
  const file = written("Berths.xlsx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], NO_RENDERER);
  const cells: readonly (readonly [formula: string, text: string])[] = [
    ['TEXT(1,"000")', "001"],
    ['TEXT(12.5,"0.00")', "12.50"],
    ['TEXT(0.25,"0%")', "25%"],
    ['"Pier "&TEXT(7,"00")', "Pier 07"],
    ['TEXT(18,"$#,##0.00")', "$18.00"],
    ['TEXT(0.5,"hh:mm")', "12:00"],
    ['TEXT(5,"d mmm yyyy")', "5 Jan 1900"],
    ['TEXT(60,"dd/mm/yyyy")', "29/02/1900"],
  ];
  appendFileSync(
    join(`${file}.ao`, "sheets", "Sheet1.md"),
    cells.map(([formula], i) => `A${i + 1}: =${formula}\n`).join(""),
  );
  const saved = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const texts = cells.map((_, i) => {
    const c = m.model.sheets[0]?.cells.get(i + 1, 1)?.cached;
    return c?.kind === "text" ? c.s : "(none)";
  });
  expect(texts).toEqual(cells.map(([, text]) => text));
  expect(saved.text).not.toContain("1900-03-01");
});
