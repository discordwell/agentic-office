// A sheet that prints too small for what stands beside its list past an empty column: the receipt names first the print
// area that prints the list alone, with its scale and the cells it leaves out, and then the way to print all of it.
// And on a sheet fitted to its page across, a text cut off is to be wrapped, not its column widened, where the wider
// column would print the sheet smaller still.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { printPagesOf } from "@agentic-office/service/core/printing";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const at = (file: string, path: string): string => join(`${file}.ao`, path);

async function save(file: string): Promise<string> {
  const said = await runAo(["save", file], NO_RENDERER);
  expect({ exit: said.exit, text: said.text }).toMatchObject({ exit: 0 });
  return said.text;
}

const edit = (file: string, path: string, change: (text: string) => string): void =>
  writeFileSync(at(file, path), change(readFileSync(at(file, path), "utf8")));
/** The sheet's line in book.md with these words alone. */
const printed = (file: string, words: string): void =>
  edit(file, "book.md", (t) => t.replace(/^1\. Sheet1.*$/mu, `1. Sheet1 · ${words}`));

const STALLS = [
  "1 | Stall | Wares | Kept by | Place | Rate | Due",
  "2 | Thatch | Reed and straw | Hatter | North row | 40 | 280",
  "3 | Withy | Baskets | Cooper | North row | 55 | 385",
  "4 | Tallow | Candles and soap | Chandler | South row | 35 | 245",
  "5 | Suede | Gloves and bags | Glover | South row | 60 | 420",
];
const BESIDE = ["H1: Settings", "H2: Days the fair is open", "I2: 7", "H3: Least rate of a stall by the gate", "I3: 35"];

/** A new workbook: a list in A to F, `beside` past the empty column G, one page wide on A4 lying down. */
async function fair(beside: readonly string[], widths: string): Promise<{ file: string; text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Fair.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(at(file, "sheets/Sheet1.md"), [...STALLS, ...beside].join("\n"));
  printed(file, "A4 · landscape · one page wide");
  edit(file, "format.md", (t) => `${t.trimEnd()}\nwidths: ${widths}\n`);
  return { file, text: await save(file) };
}

/** The percent the saved file's sheet prints at. */
function scaleOf(file: string): number {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const [s] = m.model.sheets;
  if (s === undefined) throw new Error("no sheet");
  return printPagesOf(m.model, s).scale;
}

const flag = (text: string): string => /^- ⚑ .* prints too small to read.*$/mu.exec(text)?.[0] ?? "";
const WIDE = "A 20 · B 30 · C 30 · D 20 · E:F 12 · H 80 · I 14";

describe("a list with settings beside it past an empty column, printed too small", () => {
  it("is told to print alone first, and does so at the scale named", async () => {
    const { file, text } = await fair(BESIDE, WIDE);
    const line = flag(text);
    const only = /; with ` · (prints only A1:F5)` on its line in book\.md, it prints at about (\d+)%, without H1:I3, which stands beside the list; or, to print all of it, with /u;
    expect(line).toMatch(only);
    const [, area = "", scale = ""] = only.exec(line) ?? [];
    expect(Number(scale)).toBeGreaterThanOrEqual(70);
    printed(file, `A4 · landscape · one page wide · ${area}`);
    expect(flag(await save(file))).toBe("");
    expect(scaleOf(file)).toBe(Number(scale));
  });

  it("is not told so where what stands beside it is as long a list, which would not print", async () => {
    const other = STALLS.map((l) => `H${l.replace(/^(\d+) \| ([^|]+) \| ([^|]+) \|.*$/u, "$1: $2\nI$1: $3")}`);
    const { text } = await fair([...other, "J1: Wall", ...[2, 3, 4, 5].map((r) => `J${r}: Whitewashed`)], WIDE);
    expect(flag(text)).toContain("prints too small to read");
    expect(flag(text)).not.toContain("prints only");
  });

  it("is told so on a sheet the file had that prints on several pages across", async () => {
    const s = new XSheet("Sheet1");
    for (const [k, l] of STALLS.entries()) s.line(k + 1, 1, l.split(" | ").slice(1).map((v) => ({ v: /^\d+$/u.test(v) ? Number(v) : v })));
    s.line(1, 8, [{ v: "Settings" }]);
    s.line(2, 8, [{ v: "Days the fair is open" }, { v: 7 }]);
    for (const [col, width] of [[1, 20], [2, 30], [3, 30], [4, 20], [5, 12], [6, 12], [8, 80], [9, 14]] as const) s.cols.push({ min: col, max: col, width });
    const file = bookFile("Fair.xlsx", [s]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    edit(file, "sheets/Sheet1.md", (t) => t.replace("| Glover |", "| Saddler |"));
    expect(await save(file)).toMatch(
      /^- Sheet1 prints its rows across \d pages, and only the first shows column A; if the person wants it on paper, ` · one page wide · landscape · prints only A1:F5` on its line in book\.md prints it one page across at about \d+%, without H1:I2, which stands beside the list; or, to print all of it, ` · prints column A at the left of each page` repeats column A on each page$/mu,
    );
  });
});

describe("a text cut off on a sheet one page wide", () => {
  const long = (place: string): readonly string[] => [`D3: ${place}`];
  const cut = (text: string): string => /^- Sheet1 column D: .*$/mu.exec(text)?.[0] ?? "";

  it("is to be wrapped where the wider column would print in small type, and then prints whole and as large", async () => {
    const { file, text } = await fair(long("At the far end of the north row, past the well and the smithy, by the old gate to the common"), "A 20 · B 30 · C 30 · D 70 · E:F 12");
    const wrap = /: D3, which this save wrote, shows its text cut off by the next cell; leave column D at width 70 and wrap it: one line would take width \d+, which prints the sheet at about (\d+)%, not (\d+)%$/u;
    expect(cut(text)).toMatch(wrap);
    const [, then, now] = wrap.exec(cut(text)) ?? [];
    expect(Number(now)).toBe(scaleOf(file));
    expect(Number(then)).toBeLessThan(Number(now));
    edit(file, "format.md", (t) => `${t.trimEnd()}\nD3: wrap\n`);
    expect(cut(await save(file))).toBe("");
    expect(scaleOf(file)).toBe(Number(now));
  });

  it("is given its width where that makes a small print smaller by a hundredth, which nobody sees", async () => {
    const { text } = await fair(long("By the old gate"), "A 50 · B 60 · C 50 · D 12 · E:F 12");
    expect(cut(text)).toMatch(/width \d+ shows it whole \(it is 12\): set D \d+ on format\.md's widths line, or wrap it$/u);
  });

  it("is given its width where the sheet still prints in a size that reads", async () => {
    const { text } = await fair(long("At the far end of the north row"), "A 20 · B 20 · C 12 · D 16 · E:F 12");
    expect(cut(text)).toMatch(/width \d+ shows it whole \(it is 16\): set D \d+ on format\.md's widths line, or wrap it$/u);
  });
});
