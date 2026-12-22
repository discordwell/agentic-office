// The kind a chart's line in charts.md names, changed: a column chart's bars lie down for `bar` and a bar chart's
// stand up for `column`, each axis then as a new chart of that kind has it (c:barDir, c:axPos, the first category at
// the top of lying bars and at the left of standing ones), with the rest of the chart kept. No other kind is drawn
// from the chart that is there: the line is refused, exit 1, with the ways on.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { chartXmlOf, withChartXml } from "./testing/chart-xml.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const ao = (...args: string[]) => runAo(args, NO_RENDERER);
const chartsPath = (file: string): string => join(`${file}.ao`, "charts.md");
const lineOf = (file: string): string =>
  /^chart(?: 1)?: .*$/mu.exec(readFileSync(chartsPath(file), "utf8"))?.[0] ?? "";
const LINE =
  '"Cones used" · at E1:K15 · categories A2:A4 · series B2:B4 named B1 · series C2:C4 named C1 · axes "Stint" / "Cones" · legend bottom';

/** Sheet "Kilned": the cones three stints used, with one chart of `kind`, saved and laid out. */
async function charted(kind: string, more = ""): Promise<string> {
  const s = new XSheet("Kilned");
  const rows = [
    ["Stint", "Cones", "Slumped"],
    ["Raku", 41, 3],
    ["Bisque", 72, 5],
    ["Slipware", 96, 2],
  ];
  rows.forEach((r, i) => s.line(i + 1, 1, r.map((v) => ({ v }))));
  const file = bookFile("Kilned.xlsx", [s]);
  await ao("open", file);
  const was = readFileSync(chartsPath(file), "utf8").trimEnd();
  writeFileSync(chartsPath(file), `${was}\n## Kilned\nchart: ${kind} ${LINE}${more}\n`);
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Chart 1's line changed and saved. */
async function changed(file: string, to: (line: string) => string) {
  const text = readFileSync(chartsPath(file), "utf8");
  const line = lineOf(file);
  expect(to(line)).not.toBe(line);
  writeFileSync(chartsPath(file), text.replace(line, () => to(line)));
  return ao("save", file);
}

const value = (xml: string, name: string): string => new RegExp(`<c:${name} val="([^"]*)"`, "u").exec(xml)?.[1] ?? "none";

/** The way the bars run, and each axis's side, direction, crossing and its title's words and turn. */
function drawn(file: string) {
  const xml = chartXmlOf(file);
  const axis = (name: string) => {
    const ax = new RegExp(`<c:${name}>.*?</c:${name}>`, "su").exec(xml)?.[0] ?? "";
    const title = /<c:title.*?<\/c:title>/su.exec(ax)?.[0] ?? "";
    return {
      side: value(ax, "axPos"),
      runs: value(ax, "orientation"),
      crosses: value(ax, "crosses"),
      title: /<a:t>([^<]*)<\/a:t>/u.exec(title)?.[1] ?? "none",
      turned: Number(/<a:bodyPr[^>]* rot="(-?\d+)"/u.exec(title)?.[1] ?? 0) / 60_000,
    };
  };
  return { bars: value(xml, "barDir"), across: axis("catAx"), up: axis("valAx") };
}

const LYING = {
  bars: "bar",
  across: { side: "l", runs: "maxMin", crosses: "autoZero", title: "Stint", turned: -90 },
  up: { side: "b", runs: "minMax", crosses: "max", title: "Cones", turned: 0 },
};
const STANDING = {
  bars: "col",
  across: { side: "b", runs: "minMax", crosses: "autoZero", title: "Stint", turned: 0 },
  up: { side: "l", runs: "minMax", crosses: "autoZero", title: "Cones", turned: -90 },
};

describe("a chart line's kind, changed", () => {
  it("lays a column chart's bars down for `bar`, as a new bar chart's lie", async () => {
    const file = await charted("column");
    const was = lineOf(file);
    const s = await changed(file, (l) => l.replace(": column ", ": bar "));
    expect({ exit: s.exit, first: s.text.split("\n")[0] }).toEqual({
      exit: 0,
      first: "Saved Kilned.xlsx: 1 change written. Its pages are not drawn.",
    });
    expect(drawn(file)).toEqual(LYING);
    expect(drawn(await charted("bar"))).toEqual(LYING);
    expect(lineOf(file)).toBe(`${was.replace(": column ", ": bar ")} · first at top`);
  });

  it("stands a bar chart's bars up for `column`, its `first at top` left on the line or not", async () => {
    for (const end of ["", " · first at top"]) {
      const file = await charted("bar");
      const s = await changed(file, (l) => l.replace(": bar ", ": column ").replace(" · first at top", end));
      expect({ exit: s.exit, drawn: drawn(file) }).toEqual({ exit: 0, drawn: STANDING });
      expect(lineOf(file)).toMatch(/^chart 1: column "Cones used" .* · legend bottom$/u);
    }
  });

  it("writes the other parts changed on the same line, each axis title along its new side", async () => {
    const file = await charted("column");
    const s = await changed(file, (l) =>
      `${l.replace(": column ", ": bar ").replace('"Stint" / "Cones"', '"Engobe" / "Used"')} · stacked · first at bottom`,
    );
    expect(s.exit).toBe(0);
    expect(drawn(file)).toEqual({
      bars: "bar",
      across: { ...LYING.across, runs: "minMax", title: "Engobe" },
      up: { ...LYING.up, crosses: "autoZero", title: "Used" },
    });
    expect(lineOf(file)).toMatch(/axes "Engobe" \/ "Used" .* · stacked · first at bottom$/u);
  });

  it("lets go the places and slants a file set for bars that ran the other way", async () => {
    const file = await charted("column");
    const place = "<c:layout><c:manualLayout><c:x val=\"0.4\"/><c:y val=\"0.8\"/></c:manualLayout></c:layout>";
    const xml = withChartXml(new Uint8Array(readFileSync(file)), (x) =>
      x
        .replace("<c:plotArea><c:layout/>", `<c:plotArea>${place}`)
        .replace(/(<c:catAx>.*?<c:title>.*?<\/c:tx>)/su, `$1${place}`)
        .replace(/(<c:catAx>.*<c:txPr>)<a:bodyPr\/>(.*<\/c:catAx>)/su, '$1<a:bodyPr rot="-2700000" vert="horz"/>$2'),
    );
    writeFileSync(file, xml);
    await ao("open", file);
    const s = await changed(file, (l) => l.replace(": column ", ": bar "));
    const now = chartXmlOf(file);
    const labels = /<c:catAx>.*?<c:txPr>(<a:bodyPr[^>]*>)/su.exec(now)?.[1];
    expect({ exit: s.exit, placed: now.includes("manualLayout"), labels }).toEqual({
      exit: 0,
      placed: false,
      labels: '<a:bodyPr rot="0" vert="horz"/>',
    });
  });
});

describe("a chart line's kind a save does not change", () => {
  it("is refused for line, area, scatter and pie, with the ways on, and the file stays", async () => {
    const file = await charted("column");
    const was = readFileSync(file);
    const line = lineOf(file);
    for (const kind of ["line", "area", "scatter", "pie"]) {
      const s = await changed(file, () => line.replace(": column ", `: ${kind} `));
      expect(s.exit).toBe(1);
      expect(s.text).toMatch(/^Not saved: Kilned\.xlsx is as it was/u);
      expect(s.text).toMatch(/: chart 1 is a column chart, and a save turns only a column chart into a bar chart or back/u);
      expect(s.text).toContain("write `column` again, or `chart:` for `chart 1:`");
      expect(s.text.includes("no `axes`")).toBe(kind === "pie");
      expect(readFileSync(file).equals(was)).toBe(true);
    }
  });

  it("is drawn as a new chart in its place by the line the refusal names", async () => {
    const file = await charted("line");
    expect((await changed(file, (l) => l.replace(": line ", ": bar "))).exit).toBe(1);
    const s = await changed(file, (l) => l.replace("chart 1:", "chart:"));
    expect({ exit: s.exit, drawn: drawn(file) }).toEqual({ exit: 0, drawn: LYING });
    expect(readFileSync(chartsPath(file), "utf8").match(/^chart \d+:/gmu)).toEqual(["chart 1:"]);
  });

  it("is told the kinds there are where it names none", async () => {
    const file = await charted("column");
    const s = await changed(file, (l) => l.replace(": column ", ": donut "));
    expect(s.exit).toBe(1);
    expect(s.text).toContain('"donut" is no kind of chart: write column, bar, line, pie, area or scatter');
  });
});
