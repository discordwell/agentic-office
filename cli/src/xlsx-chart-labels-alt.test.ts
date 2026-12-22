// charts.md has a form for each point's value written at it, `data labels`, and for what a chart says to a reader who
// cannot see it, `alt "…"`: on a new chart's line and on one the file holds, read back as they were written, and taken
// off with the part. A stacked bar's labels name no place outside its end, which Excel does not take. A line that asks
// for either otherwise, or for an axis title with no words, is refused with what to write.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core/opc";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const COLUMN = 'chart: column "Out and in" · at E2:L18 · categories A2:A4 · series B2:B4 named B1';

/** The text of the first part of the saved file whose name starts so. */
function part(file: string, start: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const name = packageParts(opened.doc).find((p) => p.name.startsWith(start))?.name;
  const xml = name === undefined ? undefined : partXml(opened.doc, name);
  return xml?.ok === true ? xml.xml.text : "";
}
const line = (file: string): string =>
  readFileSync(join(`${file}.ao`, "charts.md"), "utf8").split("\n").find((l) => l.startsWith("chart")) ?? "";
/** For each series of the chart, whether its own labels write its values. */
const labelled = (file: string): boolean[] =>
  [...part(file, "/xl/charts/chart").matchAll(/<c:ser>.*?<\/c:ser>/gsu)].map(([s]) =>
    /<c:dLbls>.*<c:showVal val="1"\/>.*<\/c:dLbls>/su.test(s),
  );
const alt = (file: string): string | undefined =>
  /<xdr:cNvPr\b[^>]*? descr="([^"]*)"/u.exec(part(file, "/xl/drawings/drawing"))?.[1];

/** A new workbook of three boats' days out and in, with the chart line; what its save said. */
async function charted(chart: string): Promise<{ file: string; text: string }> {
  const file = written("Coracles.xlsx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], NO_RENDERER);
  const cells = ["A1: Boat", "B1: Days out", "C1: Days in"];
  for (const [k, boat] of ["Skiff", "Punt", "Coracle"].entries())
    cells.push(`A${k + 2}: ${boat}`, `B${k + 2}: ${13 * (k + 2)}`, `C${k + 2}: ${70 - 9 * k}`);
  writeFileSync(join(`${file}.ao`, "sheets", "Sheet1.md"), `${cells.join("\n")}\n`);
  const charts = join(`${file}.ao`, "charts.md");
  writeFileSync(charts, `${readFileSync(charts, "utf8").replace("(no charts)", "").trimEnd()}\n## Sheet1\n${chart}\n`);
  return { file, text: (await runAo(["save", file], NO_RENDERER)).text };
}
async function changed(file: string, from: string | RegExp, to: string): Promise<void> {
  const charts = join(`${file}.ao`, "charts.md");
  const was = line(file);
  expect(was.replace(from, to)).not.toBe(was);
  writeFileSync(charts, readFileSync(charts, "utf8").replace(was, was.replace(from, to)));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
}

describe("a chart line's `data labels` and `alt`", () => {
  it("are written with a new chart, and read back", async () => {
    const { file } = await charted(`${COLUMN} · series C2:C4 named C1 · data labels · alt "Skiffs & punts stay in"`);
    expect(labelled(file)).toEqual([true, true]);
    expect(alt(file)).toBe("Skiffs &amp; punts stay in");
    expect(line(file)).toMatch(/ · data labels · legend bottom · alt "Skiffs & punts stay in"$/u);
  });

  it("are put on a chart the file holds, changed, and taken off with the part", async () => {
    const { file } = await charted(COLUMN);
    expect([labelled(file), alt(file)]).toEqual([[false], undefined]);
    await changed(file, /$/u, ' · data labels · alt "Punts stay in"');
    expect([labelled(file), alt(file)]).toEqual([[true], "Punts stay in"]);
    await changed(file, "Punts stay in", "Coracles go out");
    expect([labelled(file), alt(file)]).toEqual([[true], "Coracles go out"]);
    await changed(file, / · data labels · alt .*$/u, "");
    expect(labelled(file)).toEqual([false]);
    expect(alt(file) ?? "").toBe("");
    expect(line(file)).not.toMatch(/data labels|alt/u);
  });

  it("write a series added to a labelled chart with its values too, in the code the axis draws", async () => {
    const { file } = await charted(`${COLUMN} · values as 0.0 · data labels`);
    await changed(file, " · values as", " · series C2:C4 named C1 · values as");
    expect(labelled(file)).toEqual([true, true]);
    expect(part(file, "/xl/charts/chart").match(/<c:dLbls><c:numFmt formatCode="0\.0" sourceLinked="0"\/>/gu)?.length).toBe(2);
  });

  it("name no place outside a bar's end once the bars are stacked, new or changed", async () => {
    const two = `${COLUMN} · series C2:C4 named C1 · data labels`;
    const made = await charted(`${two} · stacked`);
    const turned = await charted(two);
    expect(part(turned.file, "/xl/charts/chart")).toContain('<c:dLblPos val="outEnd"/>');
    await changed(turned.file, " · data labels", " · data labels · stacked");
    for (const { file } of [made, turned]) {
      expect(labelled(file)).toEqual([true, true]);
      expect(part(file, "/xl/charts/chart")).toContain('<c:grouping val="stacked"/>');
      expect(part(file, "/xl/charts/chart")).not.toContain("outEnd");
    }
  });
});

describe("a chart line that asks for them otherwise", () => {
  it.each([
    ['axes ""', "write `axes none / none`"],
    ['axes "Boat"', 'write `axes "Boat" / none`'],
    ["labels values", "`data labels` writes each point's value at it"],
    ['alt ""', "or leave the part out for none"],
    ["values shown", "data labels, stacked, 100% stacked, first at top, first at bottom, alt"],
  ])("is refused with what to write: %s", async (words, told) => {
    expect((await charted(`${COLUMN} · ${words}`)).text).toContain(told);
  });
});
