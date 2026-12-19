// A chart the save added after deleting another in the same save is measured against the charts the saved file
// holds, by the number it has there: it does not lie over the chart it replaced, and a chart it does lie over is
// named by its own title.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const chartsPath = (file: string): string => join(`${file}.ao`, "charts.md");

/** Sheet "Casks": three casks and the staves each takes. */
function casks(): XSheet {
  const s = new XSheet("Casks");
  s.line(1, 1, [{ v: "Cask" }, { v: "Staves" }]);
  s.line(2, 1, [{ v: "firkin" }, { v: 18 }]);
  s.line(3, 1, [{ v: "kilderkin" }, { v: 22 }]);
  s.line(4, 1, [{ v: "tun" }, { v: 40 }]);
  return s;
}

const PARTS = "categories A2:A4 · series B2:B4 named B1";

/** charts.md with its `chart N:` lines in `drop` removed and `add` written under the sheet's heading. */
function rewrite(file: string, drop: readonly number[], add: readonly string[]): void {
  const lines = readFileSync(chartsPath(file), "utf8").trimEnd().split("\n");
  const kept = lines.filter((l) => !drop.some((n) => l.startsWith(`chart ${n}:`)));
  const head = kept.findIndex((l) => l === "## Casks");
  const out = head < 0 ? [...kept.filter((l) => l !== "(no charts)"), "## Casks", ...add] : kept;
  if (head >= 0) out.splice(head + 1, 0, ...add);
  writeFileSync(chartsPath(file), `${out.join("\n")}\n`);
}

/** The workbook with `first` saved as its charts, then `drop` deleted and `then` added in one save: its text. */
async function replaced(
  first: readonly string[],
  drop: readonly number[],
  then: readonly string[],
): Promise<{ text: string; charts: string }> {
  const file = bookFile("Casks.xlsx", [casks()]);
  await runAo(["open", file], NO_RENDERER);
  rewrite(file, [], first);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  rewrite(file, drop, then);
  const text = (await runAo(["save", file], NO_RENDERER)).text;
  return { text, charts: readFileSync(chartsPath(file), "utf8") };
}

it("says nothing lies over a chart the same save deleted at the same place", async () => {
  const r = await replaced(
    [`chart: bar "Staves a cask" · at D1:J15 · ${PARTS}`],
    [1],
    [`chart: column "Staves, most first" · at D1:J15 · ${PARTS}`],
  );
  expect({
    over: r.text.includes("lies over"),
    one: r.charts.match(/^chart \d+:/gmu)?.length,
  }).toEqual({ over: false, one: 1 });
});

it("names the chart the new one lies over, and the new one, by their numbers in the saved file", async () => {
  const r = await replaced(
    [`chart: bar "Staves a cask" · at D1:J15 · ${PARTS}`, `chart: line "Staves by cask" · at D20:J34 · ${PARTS}`],
    [1],
    [`chart: column "Staves, most first" · at D22:J36 · ${PARTS}`],
  );
  expect(r.text).toContain('⚑ Casks chart 2 "Staves, most first" at D22:J36 lies over chart 1 "Staves by cask",');
});
