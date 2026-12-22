// A new sheet's formulas whose cells give them no number format, as a price divided by another, show every decimal they
// have beside figures in dollars. The receipt names them once with the line that gives them a format, and that line
// settles it. Whole figures, figures of two decimals, and sheets that held cells are not named.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const said = (text: string): string[] => text.split("\n").filter((l) => l.includes("no number format on"));
const MONEY = "B2:C4: number $#,##0";

async function saved(file: string, sheet: string, looks: string): Promise<string> {
  const [cells, format] = [join(`${file}.ao`, "sheets/Sheet1.md"), join(`${file}.ao`, "format.md")];
  if (sheet !== "") writeFileSync(cells, sheet);
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${looks}\n`);
  return (await runAo(["save", file], NO_RENDERER)).text;
}

it("names the new formulas that show every decimal beside formatted figures, once, with a line that settles it", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Clay.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const lines =
    "1 | Clay | Bought | Sold | Part | Pots\n2 | Red | 310 | 110 | =C2/B2 | =2*3\n3 | White | 270 | 80 | =C3/B3 | =5/4\n4 | Grey | 190 | 60 | =C4/B4 | =7+1\n";
  const first = said(await saved(file, lines, MONEY));
  expect(first).toHaveLength(1);
  expect(first[0]).toMatch(/^- no number format on Sheet1!D2:D4, which show every decimal, as 0\.35483870\d+, /u);
  const line = /write one, as `([^`]+)`/u.exec(first[0] ?? "")?.[1] ?? "";
  expect(line).toBe("D2:D4: number 0.00");
  expect(said(await saved(file, "", line))).toEqual([]);
});

it("names none on a sheet that held cells", async () => {
  const s = new XSheet("Sheet1");
  const money = { numFmt: '"$"#,##0' };
  s.line(1, 1, [{ v: "Clay" }, { v: "Bought" }, { v: "Sold" }]);
  s.line(2, 1, [{ v: "Red" }, { v: 310, s: money }, { v: 110, s: money }]);
  const file = bookFile("Clay.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const cells = join(`${file}.ao`, "sheets/Sheet1.md");
  writeFileSync(cells, `${readFileSync(cells, "utf8").trimEnd()}\nD2: =C2/B2\n`);
  expect(said((await runAo(["save", file], NO_RENDERER)).text)).toEqual([]);
});
