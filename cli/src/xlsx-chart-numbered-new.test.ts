// A new chart typed with a number, `chart 1: line "Bids" ...`, as the lines of the charts that stand look: where no chart
// of the sheet has that number it is a new chart, as `chart:` makes one; where one has, the line is that chart's.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const ao = (...args: string[]) => runAo(args, { PATH: "" });
const path = (file: string): string => join(`${file}.ao`, "charts.md");
const charts = (file: string): string[] => readFileSync(path(file), "utf8").split("\n").filter((l) => l.startsWith("chart"));

/** Sheet "Auction": what three lots fetched, laid out, with no chart. */
async function auction(): Promise<string> {
  const s = new XSheet("Auction");
  s.line(1, 1, [{ v: "Lot" }, { v: "Bids" }, { v: "Hammer" }]);
  ["Clock", "Sideboard", "Etching"].forEach((l, i) => s.line(i + 2, 1, [{ v: l }, { v: 7 + 4 * i }, { v: 120 + 85 * i }]));
  const file = bookFile("Auction.xlsx", [s]);
  await ao("open", file);
  return file;
}
const line = (n: string, title: string, col: string, at: string): string =>
  `chart${n}: line "${title}" · at ${at} · categories A2:A4 · series ${col}2:${col}4 named ${col}1`;

async function typed(file: string, ...lines: string[]) {
  const was = readFileSync(path(file), "utf8").trimEnd();
  writeFileSync(path(file), `${was}\n${was.includes("## Auction") ? "" : "## Auction\n"}${lines.join("\n")}\n`);
  return ao("save", file);
}

describe("a chart's line with a number no chart of its sheet has", () => {
  it("is a new chart on a sheet with none", async () => {
    const file = await auction();
    const s = await typed(file, line(" 1", "Bids", "B", "E2:L16"));
    expect({ exit: s.exit, charts: charts(file) }).toEqual({
      exit: 0,
      charts: [expect.stringMatching(/^chart 1: line "Bids" · at E2:L16 · categories Auction!A2:A4 · series Auction!B2:B4 named Auction!B1/u)],
    });
  });

  it("is a new chart each, for two of them and beside one that stands, which stays as it is", async () => {
    const file = await auction();
    await typed(file, line("", "Bids", "B", "E2:L16"));
    const [first] = charts(file);
    const s = await typed(file, line(" 2", "Hammer price", "C", "E18:L32"), line(" 3", "Bids again", "B", "E34:L48"));
    expect(s.exit).toBe(0);
    expect(charts(file)).toEqual([first, expect.stringMatching(/^chart 2: line "Hammer price"/u), expect.stringMatching(/^chart 3: line "Bids again"/u)]);
  });

  it("is the standing chart's where one has the number: a second line for it is named, and nothing is drawn over", async () => {
    const file = await auction();
    await typed(file, line("", "Bids", "B", "E2:L16"));
    const [first] = charts(file);
    const s = await typed(file, line(" 1", "Hammer price", "C", "E18:L32"));
    expect(s.exit).toBe(1);
    expect(s.text).toContain("is chart 1's already, and a chart has one line");
    expect(charts(file)[0]).toBe(first);
  });

  it("not written beside one that is, stays a new chart's line, and the next save draws it over none", async () => {
    const file = await auction();
    const bad = line(" 1", "Bids", "B", "E2:L16").replace("line", "spiral");
    expect((await typed(file, bad, line(" 2", "Hammer price", "C", "E18:L32"))).exit).toBe(1);
    expect(charts(file)).toEqual([expect.stringMatching(/^chart 1: line "Hammer price"/u), bad.replace("chart 1:", "chart:")]);
    writeFileSync(path(file), readFileSync(path(file), "utf8").replace("spiral", "column"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(charts(file).map((l) => l.split(" · ")[0])).toEqual(['chart 1: line "Hammer price"', 'chart 2: column "Bids"']);
  });
});

describe("a standing chart's line a save does not write", () => {
  it("keeps to its chart where the save takes out one before it", async () => {
    const file = await auction();
    await typed(file, line("", "Bids", "B", "E2:L16"), line("", "Hammer price", "C", "E18:L32"));
    const was = readFileSync(path(file), "utf8");
    writeFileSync(path(file), was.replace(/^chart 1:.*\n/mu, "").replace("chart 2: line", "chart 2: spiral"));
    expect((await ao("save", file)).exit).toBe(1);
    expect(charts(file)).toEqual([expect.stringMatching(/^chart 1: spiral "Hammer price"/u)]);
    writeFileSync(path(file), readFileSync(path(file), "utf8").replace("spiral", "line").replace("Hammer price", "Hammer"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(charts(file)).toEqual([expect.stringMatching(/^chart 1: line "Hammer"/u)]);
  });
});
