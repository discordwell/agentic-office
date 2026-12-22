// A sheet set out for rows to come, by a look or by formulas that show nothing yet, prints pages with no value on them:
// the receipt and the look's note give the print area to write on its line in book.md, which ends at the last page that
// holds a value, and written so the sheet prints those pages alone with every look kept.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const BORDERS = "A2:C1000: border thin";
const ROWS = "A1: Dinghy\nB1: Winch\nC1: Fathoms\nA2: Coracle\nB2: 2\nC2: 3.5\n";

const part = (file: string, name: string): string => join(`${file}.ao`, name);

async function saved(file: string): Promise<string> {
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  return r.text;
}

/** A new workbook with `rows` typed in Sheet1 and not saved yet. */
async function book(rows = ROWS): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Skiffs.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(part(file, "sheets/Sheet1.md"), rows);
  return file;
}

function formatted(file: string, line: string): void {
  const at = part(file, "format.md");
  writeFileSync(at, `${readFileSync(at, "utf8").trimEnd()}\n## Sheet1\n${line}\n`);
}

/** Sheet1's line in book.md as `to` makes it. */
function lined(file: string, to: (line: string) => string): void {
  const at = part(file, "book.md");
  writeFileSync(at, readFileSync(at, "utf8").replace(/^1\. Sheet1.*$/mu, to));
}

/** What the receipt says of how Sheet1 prints. */
const printing = (text: string): string =>
  text.split("\n").find((l) => l.startsWith("- Sheet1 prints")) ?? "";

const ONE_PAGE = /Sheet1 prints about 1 page wide and 1 tall/u;
const ADVICE = /` · (prints only A1:C(\d+))` on its line in book\.md/u;

/** The print area `text` gives for Sheet1, written in book.md and saved: what the receipt says then. */
async function followed(file: string, text: string): Promise<string> {
  expect(text).toMatch(ADVICE);
  lined(file, (l) => `${l} · ${ADVICE.exec(text)?.[1] ?? ""}`);
  return printing(await saved(file));
}

describe("pages that hold only the look of rows to come", () => {
  it("are said of a new sheet's borders, with the print area that leaves them out", async () => {
    const file = await book();
    formatted(file, BORDERS);

    const line = printing(await saved(file));

    expect(line).toMatch(/1 page wide and (\d+) tall .*; pages 2 to \1 down show no value, as rows 3 to 1000 hold none yet: if they are filled on screen, /u);
    expect(line).toMatch(ADVICE);
    // Rows of 15 points on Letter, 11 inches less its margins of 0.75: 45 fit, whatever program prints them.
    expect(ADVICE.exec(line)?.[2]).toBe("45");
    expect(await followed(file, line)).toMatch(ONE_PAGE);
    expect(readFileSync(part(file, "format.md"), "utf8")).toContain("A2:C1000");
  });

  it("are said where the sheet stood before the save that gave the look", async () => {
    const file = await book();
    await saved(file);
    formatted(file, BORDERS);

    const line = printing(await saved(file));

    expect(line).toContain("before this save, 1 wide and 1 tall");
    expect(await followed(file, line)).toMatch(ONE_PAGE);
  });

  it("have the print area beside the word that number formats stay", async () => {
    const file = await book();
    formatted(file, "C2:C1000: number 0.0");

    const line = printing(await saved(file));

    expect(line).toContain("; this save formatted rows 3 to 1000 for the rows to come, so they stay");
    expect(await followed(file, line)).toMatch(ONE_PAGE);
  });

  it("name the print area the sheet has as the one to replace", async () => {
    const file = await book();
    formatted(file, BORDERS);
    lined(file, (l) => `${l} · prints only A1:C1000`);

    const line = printing(await saved(file));

    expect(line).toMatch(/` · prints only A1:C\d+` in place of ` · prints only A1:C1000` on its line in book\.md/u);
  });

  it("set the size of a sheet fitted to one page, which the print area gives back", async () => {
    const file = await book();
    formatted(file, BORDERS);
    lined(file, (l) => `${l} · one page tall`);

    const text = await saved(file);

    const flag = text.split("\n").find((l) => l.startsWith("- ⚑ Sheet1 prints too small")) ?? "";
    expect(flag).toContain("rows 3 to 1000 hold no value yet");
    expect(printing(text)).not.toContain("prints only");
    expect(await followed(file, flag)).toMatch(/1 page wide and 1 tall at about 100%/u);
  });

  it("are given the print area in the look's note too", async () => {
    const file = await book();
    formatted(file, BORDERS);
    await saved(file);

    const look = await runAo(["look", file], drawing([["Dinghy Winch Fathoms"]]));

    expect(look.exit).toBe(0);
    const note = look.text.split("\n").find((l) => /^sheet "Sheet1" prints \d+ pages/u.test(l)) ?? "";
    expect(await followed(file, note)).toMatch(ONE_PAGE);
  });
});

describe("pages of formulas that show nothing until their rows are filled", () => {
  it("are given the print area, with every formula kept", async () => {
    const file = await book(`${ROWS}C2:C600: =IF(B2="","",B2*2)\n`.replace("C2: 3.5\n", ""));

    const line = printing(await saved(file));

    expect(await followed(file, line)).toMatch(ONE_PAGE);
    expect(readFileSync(part(file, "sheets/Sheet1.md"), "utf8")).toContain("C2:C600");
  });
});

describe("a sheet whose last page holds a value", () => {
  it("is given no print area, whatever pages before it are empty", async () => {
    const file = await book(`${ROWS}A1000: Capstan\n`);
    formatted(file, BORDERS);

    expect(printing(await saved(file))).not.toContain("prints only");
  });
});
