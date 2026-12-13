// A chart's place reads back as written: a chart a save puts at E2:K16 shows `at E2:K16` in charts.md, and that line
// written again, as a new chart in its place, saves to the same frame, not one a row and a column larger.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Bakes": cakes and pies baked on four days, no chart. */
function bakes(): Uint8Array {
  const s = new XSheet("Bakes");
  s.line(1, 1, [{ v: "Day" }, { v: "Cakes" }, { v: "Pies" }]);
  ["Mon", "Tue", "Wed", "Thu"].forEach((day, i) =>
    s.line(i + 2, 1, [{ v: day }, { v: 20 + i }, { v: 12 - i }]),
  );
  return writeXlsx({ title: "Bakes", sheets: [s], names: [], date1904: false });
}

/** The chart line of charts.md, numbered. */
const chartLine = (file: string): string =>
  readFileSync(join(`${file}.ao`, "charts.md"), "utf8")
    .split("\n")
    .find((l) => /^chart \d+:/u.test(l)) ?? "";

/** The first frame's corners in the sheet's drawing, from 0: `col,row col,row`. */
function frame(file: string): string {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!o.ok) throw new Error("the workbook does not open");
  const d = packageParts(o.doc).find((p) => /^\/xl\/drawings\/drawing\d+\.xml$/u.test(p.name));
  const x = d === undefined ? undefined : partXml(o.doc, d.name);
  const text = x?.ok === true ? x.xml.text : "";
  return [...text.matchAll(/<xdr:col>(\d+)<\/xdr:col>.*?<xdr:row>(\d+)<\/xdr:row>/gsu)]
    .slice(0, 2)
    .map((m) => `${m[1]},${m[2]}`)
    .join(" ");
}

it("reads a chart's place back as written, and saves that line written again to the same frame", async () => {
  const file = written("Bakes.xlsx", bakes());
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "charts.md");
  writeFileSync(
    path,
    `${readFileSync(path, "utf8").replace("(no charts)", "").trimEnd()}\n## Bakes\nchart: column "Cakes a day" · at E2:K16 · categories A2:A5 · series B2:B5 named B1\n`,
  );
  await runAo(["save", file], NO_RENDERER);
  const first = { line: chartLine(file), frame: frame(file) };
  // The line written again as a new chart: its number taken off, so the save deletes the chart and adds this one.
  writeFileSync(path, readFileSync(path, "utf8").replace(/^chart \d+:/mu, "chart:"));
  await runAo(["save", file], NO_RENDERER);
  expect({
    at: /· at E2:K16 ·/u.test(first.line),
    first: first.frame,
    again: frame(file),
  }).toEqual({ at: true, first: "4,1 11,16", again: "4,1 11,16" });
});
