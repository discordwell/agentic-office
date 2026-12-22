// A look line a save writes only part of is said so once each: its receipt line names the words written, and the line
// under "Not written" the words that were not, where both gave the whole line. A refused line of format.md stays in the
// folder as written, so the next save names it again, where it was gone and that save said there was nothing to save.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A new workbook of a punt's gear, saved with these lines in format.md: its files, and the save's receipt. */
async function gear(...looks: readonly string[]) {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Punt.xlsx");
  await runAo(["new", file], NO_RENDERER);
  const [sheet, format] = [join(`${file}.ao`, "sheets/Sheet1.md"), join(`${file}.ao`, "format.md")];
  writeFileSync(sheet, "1 | Gear | Count\n2 | Bailer | 4 dry\n3 | Quant | 9 dry\n");
  appendFileSync(format, `\n## Sheet1\n${looks.join("\n")}\n`);
  return { sheet, format, save: () => runAo(["save", file], NO_RENDERER), ...(await runAo(["save", file], NO_RENDERER)) };
}

const linesOf = (format: string): string[] =>
  (readFileSync(format, "utf8").split("## Sheet1\n")[1] ?? "").split("\n").filter((l) => l !== "");

describe("a look line with a word no save sets", () => {
  it("is said written for its other words and not written for that one", async () => {
    const { text, exit } = await gear("A1:B1: bold · align justify");
    expect(exit).toBe(1);
    expect(text).toMatch(/^- format\.md line \d+: bold$/mu);
    expect(text).toMatch(/^- format\.md line \d+, now \d+: A1:B1: bold · align justify: "align justify" is shown/mu);
  });

  it("stays as written, and the next save names it again and writes nothing", async () => {
    const k = await gear("A1:B1: bold · align justify", "A2:B3: size 9");
    expect(linesOf(k.format)).toEqual(expect.arrayContaining(["A1:B1: bold · align justify", "A2:B3: size 9"]));
    const again = await k.save();
    expect(again.exit).toBe(1);
    expect(again.text).toMatch(/A1:B1: bold · align justify: "align justify" is shown/u);
    expect(again.text).not.toMatch(/changes? written|Nothing to save/u);
  });

  it("stays beside the lines a later save writes, until it is taken out", async () => {
    const k = await gear("A1:B1: bold");
    appendFileSync(k.format, "A2:B2: align distributed\n");
    writeFileSync(k.sheet, readFileSync(k.sheet, "utf8").replace(/9 dry$/mu, "10 dry"));
    expect((await k.save()).text).toMatch(/B3 9 dry → 10 dry/u);
    expect(linesOf(k.format)).toEqual(["A1:B1: bold", "A2:B2: align distributed"]);
    writeFileSync(k.format, readFileSync(k.format, "utf8").replace("A2:B2: align distributed\n", ""));
    expect(await k.save()).toMatchObject({ exit: 0 });
  });

  it("is quoted whole with its sheet where the save moved the sheet's rows, as its cells may be others now", async () => {
    const k = await gear("A1:B1: bold");
    appendFileSync(k.format, "B3: like Leat!B5\n");
    appendFileSync(k.sheet, "insert 1 row after 2\nA3: Mop\nB3: 2\n");
    expect((await k.save()).text).toMatch(
      /format\.md line \d+ as you wrote it, under ## Sheet1: B3: like Leat!B5: not written, since no sheet Leat/u,
    );
    expect(linesOf(k.format)).toEqual(["A1:B1: bold"]);
  });
});

describe("a rule line no save makes", () => {
  it("stays as written beside the sheet's other rules", async () => {
    const rule = "validation B2:B3: whole numbers from 1 to 20";
    const k = await gear("validation A2:A3: takes one of: Bailer, Quant", rule);
    expect(k.exit).toBe(1);
    expect(linesOf(k.format)).toEqual(["validation A2:A3: takes one of: Bailer, Quant", rule]);
    expect((await k.save()).text).toMatch(/no validation rule of Sheet1 reads/u);
  });
});
