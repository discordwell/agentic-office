// A refused formula line over cells that hold another formula: the receipt says what the cells keep, and the folder
// shows that formula under the line it holds back, so the values the rows show are not read as the refused line's.
// The next save reads that `#` line as the layout's own.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const BEDS = "Beds!$C$2:$C$10,Beds!$B$2:$B$10,$A4";
const MEAN = `B4:B6: =AVERAGEIFS(${BEDS})`;
const LOW = `=MINIFS(${BEDS})`;
const TOP = `=MAXIFS(${BEDS})`;
const SPREAD = "=STDEV.S(IF(Beds!$B$2:$B$10=$A4,Beds!$C$2:$C$10))";
const CROPS = [4, 9, 7, 2, 6, 5, 8, 3, 6];

/** Beds of three groups, and Totals with a mean, a low and a top per group; then a spread put in the low's place. */
async function respread(): Promise<{ readonly file: string; readonly text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Beds.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const folder = `${file}.ao`;
  const groups = ["upper", "middle", "lower"];
  writeFileSync(join(folder, "book.md"), "1. Beds\n2. Totals\n");
  const beds = CROPS.flatMap((n, k) => [
    `A${k + 2}: b${k + 1}`,
    `B${k + 2}: ${groups[Math.floor(k / 3)] ?? ""}`,
    `C${k + 2}: ${n}`,
  ]);
  writeFileSync(join(folder, "sheets/Beds.md"), `${["A1: bed", "B1: group", "C1: crop", ...beds].join("\n")}\n`);
  const totals = ["A3: group", "B3: mean", "C3: low", "D3: top", "A4: upper", "A5: middle", "A6: lower"];
  const filled = [MEAN, `C4:C6: ${LOW}`, `D4:D6: ${TOP}`];
  writeFileSync(join(folder, "sheets/Totals.md"), `${[...totals, ...filled].join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  const lines = [
    "## A3:E6: a row a line, its cells in columns A to E · header row 3",
    "3 | group | mean | spread | low | top",
    MEAN,
    `C4:C6: ${SPREAD}`,
    `D4:D6: ${LOW}`,
    `E4:E6: ${TOP}`,
    "4 | upper",
    "5 | middle",
    "6 | lower",
  ];
  writeFileSync(join(folder, "sheets/Totals.md"), `${lines.join("\n")}\n`);
  const { text } = await runAo(["save", file], NO_RENDERER);
  return { file, text };
}

it("says what the cells of a refused formula line keep, in the receipt and in the folder", async () => {
  const { file, text } = await respread();
  const refused = text.split("\n").find((l) => l.includes("not written, since"));
  const totals = readFileSync(join(`${file}.ao`, "sheets/Totals.md"), "utf8").split("\n");
  const at = totals.indexOf(`C4:C6: ${SPREAD}`);
  expect({ keep: refused?.endsWith(` C4:C6 keep ${LOW}.`), under: totals[at + 1] }).toEqual({
    keep: true,
    under: `# C4:C6 hold ${LOW} still: the line above was not written`,
  });
});

it("reads the line it put under the held-back line as its own at the next save", async () => {
  const { file } = await respread();
  const again = await runAo(["save", file], NO_RENDERER);
  expect(again.text).not.toMatch(/kept by no save|a # line/u);
});
