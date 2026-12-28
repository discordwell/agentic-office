// A scatter whose x values are a formula column the same save writes is written in that save: the formulas give
// numbers once worked out, which the scatter's check takes them to give. And a chart line is refused only for the
// cells it reads: a column chart beside a refused scatter is written.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const COLUMN = 'chart: column "Mean weight by band" · at I2:O16 · categories F2:F3 · series G2:G3';

/** A book of ten rows of a top, a bottom and a weight, and two bands of a mean each, saved. */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Gravel.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const rows = Array.from({ length: 10 }, (_, k) => {
    const r = k + 2;
    return `A${r}: ${k * 5}\nB${r}: ${k * 5 + 10}\nC${r}: ${40 + ((k * 7) % 30)}`;
  });
  const bands = ["F1: band", "G1: mean", "F2: upper", "G2: 44", "F3: lower", "G3: 58"];
  const head = ["A1: top", "B1: bottom", "C1: weight"];
  writeFileSync(
    join(`${file}.ao`, "sheets/Sheet1.md"),
    `# Sheet1\n${[...head, ...rows, ...bands].join("\n")}\n`,
  );
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

/** `cells` added to the sheet and `charts` to charts.md, saved: the receipt, and the titles of the file's charts. */
async function saved(
  file: string,
  cells: readonly string[],
  charts: readonly string[],
): Promise<{ readonly text: string; readonly titles: readonly (string | null)[] }> {
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${cells.join("\n")}\n`);
  const at = join(`${file}.ao`, "charts.md");
  writeFileSync(at, readFileSync(at, "utf8").replace("(no charts)", `## Sheet1\n${charts.join("\n")}`));
  const { text } = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  const titles = typeof m === "string" ? [] : (m.model.sheets[0]?.charts.map((c) => c.title) ?? []);
  return { text, titles };
}

it("writes a scatter over a formula column of the same save, and the chart beside it", async () => {
  const scatter = 'chart: scatter "Weight against middle" · at I18:O32 · categories D2:D11 · series C2:C11';
  const r = await saved(await book(), ["D1: middle", "D2:D11: =(A2+B2)/2"], [COLUMN, scatter]);
  expect({ notWritten: r.text.includes("Not written"), titles: r.titles }).toEqual({
    notWritten: false,
    titles: ["Mean weight by band", "Weight against middle"],
  });
});

it("refuses a scatter over texts alone, and writes the column chart beside it", async () => {
  const scatter = 'chart: scatter "Weight against band" · at I18:O32 · categories F2:F3 · series G2:G3';
  const r = await saved(await book(), [], [COLUMN, scatter]);
  const refused = r.text.split("\n").filter((l) => l.includes("not written, since"));
  expect({ refused, titles: r.titles }).toEqual({
    refused: [expect.stringMatching(/^- charts\.md line \d+: chart: scatter "Weight against band".*holds no numbers/u)],
    titles: ["Mean weight by band"],
  });
});
