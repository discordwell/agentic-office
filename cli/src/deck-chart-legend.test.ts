// A chart's `legend:` line is written: a new chart's legend stands at the side its line names, or is not made, and a
// chart's that stands moves there, is taken out or is put in. What a line of a new chart asks that the chart does not
// draw is refused by itself, and the rest of its look is written.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { chartXmlOf, withChartXml } from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const TWO = ['  series "tern": 4 · 7 · 9', '  series "skua": 2 · 5 · 6'];

/** A new deck whose second slide is a chart of `kind` with these lines, after the save that made it. */
async function charted(kind: string, ...lines: string[]): Promise<{ readonly file: string; readonly exit: number; readonly text: string }> {
  const file = written("Gannets.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const slide = ['# slide · layout "Title and Content"', "title: Counts by month", `content: chart ${kind}`, "  categories: may · june · july", ...lines, ""];
  writeFileSync(join(`${file}.ao`, "slides/02.md"), slide.join("\n"));
  return { file, ...(await ao("save", file)) };
}

/** Where the saved chart's legend stands, as c:legendPos holds it; null with none. */
const sideOf = (file: string): string | null => /<c:legend>.*?<c:legendPos val="(\w+)"/su.exec(chartXmlOf(file))?.[1] ?? null;
const lineOf = (file: string): string | null => /^ {2}legend: (.*)$/mu.exec(readFileSync(slidePath(file, 2), "utf8"))?.[1] ?? null;

/** A save that writes every line, after which there is nothing more to save. */
async function saved(file: string): Promise<string> {
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  return s.text;
}

describe("a new chart's `legend:` line", () => {
  it.each([
    ["column", "right", "r"],
    ["line", "Top right", "tr"],
    ["pie", "bottom", "b"],
  ])("puts a %s chart's legend at the %s", async (kind, side, pos) => {
    const { file, exit, text } = await charted(kind, ...TWO.slice(0, kind === "pie" ? 1 : 2), `  legend: ${side}`);
    expect({ exit, side: sideOf(file), line: lineOf(file) }, text).toEqual({ exit: 0, side: pos, line: side.toLowerCase() });
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("is written where the chart's own legend stands there already, or is left out", async () => {
    const there = await charted("column", ...TWO, "  legend: bottom", "  text size: category axis 13 pt, legend 11 pt");
    expect({ exit: there.exit, side: sideOf(there.file) }, there.text).toEqual({ exit: 0, side: "b" });
    expect(chartXmlOf(there.file)).toMatch(/<c:legend>.*sz="1100".*<\/c:legend>/su);
    const none = await charted("column", ...TWO, "  legend: none");
    expect({ exit: none.exit, side: sideOf(none.file) }, none.text).toEqual({ exit: 0, side: null });
  });

  it("is refused where it names no side, saying where its text's size goes", async () => {
    const { exit, text } = await charted("column", ...TWO, "  legend: bottom · text 12 pt");
    expect(exit).toBe(1);
    expect(text).toMatch(/line 7: not written: "bottom · text 12 pt" is no side of a chart: .*`text size:` line, as `legend 12 pt`$/mu);
  });
});

describe("a new chart's look", () => {
  it("is written but for the sizes of texts the chart does not draw", async () => {
    const { file, exit, text } = await charted("column", '  series "tern": 4 · 7 · 9 · colour accent3', "  text size: value axis 12 pt · category axis 13 pt · tail 9 pt");
    expect(exit).toBe(1);
    expect(chartXmlOf(file)).toMatch(/<c:ser>.*?<c:spPr>.*?val="accent3"/su);
    expect(chartXmlOf(file)).toMatch(/<c:catAx>.*sz="1300".*<\/c:catAx>/su);
    const refused = text.split("\n").filter((l) => /not written/iu.test(l) && l.startsWith("- "));
    expect(refused).toEqual([
      expect.stringMatching(/line 6: .*value axis 12 pt\. Not written: the chart draws no value axis/u),
      expect.stringMatching(/line 6: not written: a chart has no text named tail: /u),
    ]);
  });

  it("is written but for a colour of a series that draws each point in its own", async () => {
    const { file, text } = await charted("pie", '  series "tern": 4 · 7 · 9 · colour accent3', "  legend: bottom");
    expect(sideOf(file)).toBe("b");
    expect(text).toMatch(/line 5: .*coloured accent3\. Not written: "tern" is drawn in a colour a point/u);
  });
});

describe("the `legend:` line of a chart that stands", () => {
  it("moves the legend, a place set by hand taken off, and takes it out once deleted", async () => {
    const { file } = await charted("column", ...TWO);
    await ao("close", file);
    const byHand = withChartXml(readFileSync(file), (xml) =>
      xml.replace(/(<c:legendPos val="b"\/>)/u, '$1<c:layout><c:manualLayout><c:x val="0.7"/><c:y val="0.1"/></c:manualLayout></c:layout>'),
    );
    writeFileSync(file, byHand);
    await ao("open", file);
    edit(file, 2, /^ {2}legend: /u, () => "  legend: left");
    expect(await saved(file)).toMatch(/line \d+: \{[a-z0-9]+\} legend set at the left$/mu);
    expect(sideOf(file)).toBe("l");
    expect(chartXmlOf(file)).not.toContain("manualLayout");
    const path = slidePath(file, 2);
    writeFileSync(path, readFileSync(path, "utf8").replace(/^ {2}legend: left\n/mu, ""));
    expect(await saved(file)).toMatch(/legend taken out$/mu);
    expect(sideOf(file)).toBeNull();
  });

  it("puts one in where the chart has none", async () => {
    const { file } = await charted("column", TWO[0] ?? "");
    expect(sideOf(file)).toBeNull();
    edit(file, 2, /^ {2}series "tern"/u, (l) => `${l}\n  legend: top`);
    await saved(file);
    expect({ side: sideOf(file), line: lineOf(file) }).toEqual({ side: "t", line: "top" });
  });
});
