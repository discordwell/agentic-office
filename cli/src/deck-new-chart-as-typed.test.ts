// The values of a new chart on a slide are drawn as they were typed: with their %, their sign of money and their
// decimals, where the chart's lines name no number format; and where its one number format cannot draw them so, or the
// lines name another, the save says what is drawn in their place.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { axisFormat, cacheFormats, chartXmlOf, labelFormats } from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A new deck with a slide of one chart of these series and other lines: its chart's lines, and the save's answer. */
async function charted(series: Readonly<Record<string, string>>, ...more: readonly string[]) {
  const file = written("Jars.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const lines = Object.entries(series).map(([name, values]) => `  series "${name}": ${values}`);
  const chart = ["chart column · x 0.90 y 1.90 w 7.00 h 4.20", "  title: Jars", "  categories: Q1 | Q2 | Q3", ...lines, ...more.map((l) => `  ${l}`)];
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), ['# slide · layout "Title Only"', "title: Jars", ...chart, ""].join("\n"));
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  return { file, said: said(text), drawn: drawn(file) };
}
const drawn = (file: string): string[] =>
  [...readFileSync(slidePath(file, 2), "utf8").matchAll(/^ {2}series "[^"]*": (.*?) · colour .*$/gmu)].map((m) => m[1] ?? "");
/** What a save says is drawn otherwise than written, each without its file and anchor. */
const said = (text: string): string[] =>
  [...text.matchAll(/^- slides\/\S+ \{[a-z0-9]+\} (series "[^"]*": written as .*)$/gmu)].map((m) => m[1] ?? "");

describe("a new chart whose lines name no number format", () => {
  it.each([
    ["40% | 35% | 25%", "40% · 35% · 25%"],
    ["40.5% | 35% | 24.5%", "40.5% · 35.0% · 24.5%"],
    ["1,200% | 40% | 35%", "1,200% · 40% · 35%"],
    ["$1,200 | $950 | $1,400", "$1,200 · $950 · $1,400"],
    ["$1.50 | $2 | $0.75", "$1.50 · $2.00 · $0.75"],
    ["$40 | 35 | 25", "$40 · $35 · $25"],
    ["-$40 | $35 | ($25)", "-$40 · $35 · -$25"],
    ["€40 | €35 | €25", "€40 · €35 · €25"],
    ["40 € | 35 € | 25 €", "40 € · 35 € · 25 €"],
    ["12.345 | 18 | 9", "12.345 · 18.000 · 9.000"],
    ["12 | 18.5 | 9", "12.0 · 18.5 · 9.0"],
  ])("draws %s as %s, and has nothing to say of it", async (typed, shown) => {
    const x = await charted({ Plum: typed });
    expect({ drawn: x.drawn, said: x.said }).toEqual({ drawn: [shown], said: [] });
  });

  it.each([
    ["40% | 35% | 25%", "12 | 14 | 11"],
    ["$1,200 | $950 | $1,400", "12 | 14 | 11"],
    ["12 | 14 | 11", "$1,200 | $950 | $1,400"],
    ["$1,200 | $950 | $1,400", "40.5% | 35.0% | 24.5%"],
    ["€40 | €35 | €25", "$40 | $35 | $25"],
  ])("draws %s beside %s each as typed, and has nothing to say of them", async (one, other) => {
    const x = await charted({ Oars: one, Jars: other });
    expect({ drawn: x.drawn, said: x.said }).toEqual({ drawn: [one, other].map((v) => v.replaceAll(" | ", " · ")), said: [] });
  });
});

describe("the page draws series typed in different signs as their lines do", () => {
  it.each([
    ["$40 | $35 | $25", "12 | 14 | 11", ["$#,##0|0", "#,##0|0"]],
    ["12 | 14 | 11", "40% | 35% | 25%", ["#,##0|0", "0%|0"]],
  ])("labels %s and %s each in its own form", async (one, other, codes) => {
    const { file } = await charted({ Oars: one, Jars: other });
    expect(labelFormats(chartXmlOf(file))).toEqual(codes);
  });

  it("with the axis of money in money beside rates on a second axis", async () => {
    const { file } = await charted({ Take: "$1,200 | $950 | $1,400", Share: "40.5% | 35.0% | 24.5% · as line · on second axis" });
    expect(axisFormat(chartXmlOf(file))).toBe("$#,##0|0");
  });

  it("with the labels a line asks for, which follow their values' own format", async () => {
    const { file } = await charted({ Jars: "12 | 14 | 11", Take: "$40 | $35 | $25" }, 'axes "Quarter" / "Jars"', "data labels");
    const xml = chartXmlOf(file);
    expect({ labels: labelFormats(xml), values: cacheFormats(xml) }).toEqual({ labels: ["none", "none"], values: ["#,##0", "$#,##0"] });
  });
});

describe("a new chart whose lines name its number format", () => {
  it("is told that bare figures are drawn a hundredfold in a % format, with how to write them", async () => {
    const x = await charted({ Plum: "40 | 35 | 25" }, "number format: 0%");
    expect(x.said).toHaveLength(1);
    expect(x.said[0]).toMatch(/written as 40 · 35 · 25, drawn as 4000% · 3500% · 2500% in .*; in a % format a value is written with its %, as `40%`$/u);
  });

  it("is told of a sign the format leaves out", async () => {
    const x = await charted({ Plum: "$40 | $35 | $25" }, "number format: #,##0");
    expect(x.said.join("\n")).toContain("written as $40 · $35 · $25, drawn as 40 · 35 · 25 in the chart's number format #,##0");
  });

  it("is told nothing of figures its format draws as typed, with a sign of its own", async () => {
    expect((await charted({ Plum: "0.4 | 0.35 | 1.2" }, "number format: 0%")).said).toEqual([]);
    expect((await charted({ Plum: "40 | 35 | 25" }, 'number format: $#,##0')).said).toEqual([]);
    expect((await charted({ Plum: "40% | 35% | 25%" }, "number format: 0%")).said).toEqual([]);
  });
});

it("names a standing chart's other series whose bare figures a new % format draws a hundredfold", async () => {
  const { file } = await charted({ Plum: "12 | 18 | 9", Pear: "7 | 11 | 14" });
  edit(file, 2, /^ {2}series "Plum"/u, (l) => l.replace("12 · 18 · 9", "12% · 18% · 9%"));
  edit(file, 2, /^ {2}number format: /u, () => "  number format: 0%");
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  expect(said(text)).toHaveLength(1);
  expect(said(text)[0]).toContain('series "Pear": written as 7 · 11 · 14, drawn as 700% · 1100% · 1400%');
});
