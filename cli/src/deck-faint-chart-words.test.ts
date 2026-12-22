// The words of a slide's chart that are hard to read on the panel or slide behind it, as the dark names and values of a
// chart typed on a dark panel, have a ⚑ with the line under the chart that mends them, `text colour: bg1`; the line is
// written on every text that stands on the chart's ground, shown under the chart, and taken off again.
import type { PartName } from "@agentic-office/types";
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, packageParts } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const PANEL = "rectangle · x 0.60 y 1.70 w 7.60 h 4.60 · fill 14213D";
const chart = (x: number, more: readonly string[] = [], kind = "column"): string[] => [
  `chart ${kind} · x ${x.toFixed(2)} y 1.90 w 7.00 h 4.20`,
  "  title: Jars by quarter",
  "  categories: Q1 | Q2 | Q3",
  '  series "Plum": 12 | 18 | 9',
  '  series "Pear": 7 | 11 | 14',
  ...more.map((l) => `  ${l}`),
];

/** A new deck whose slide 2 holds these lines under its title, and the save's answer. */
async function deck(...lines: readonly string[]): Promise<{ file: string; text: string }> {
  const file = written("Jars.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), ['# slide · layout "Title Only"', "title: Jars filled", ...lines, ""].join("\n"));
  const { exit, text } = await ao("save", file);
  expect(exit, text).toBe(0);
  return { file, text };
}

const linesOf = (file: string): string[] => readFileSync(slidePath(file, 2), "utf8").split("\n");
const flagsOf = (file: string): string[] => linesOf(file).filter((l) => l.includes("⚑"));
const inkOf = (lines: readonly string[]): string[] => lines.filter((l) => l.trim().startsWith("text colour:"));
const deckSays = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "deck.md"), "utf8").split("\n").filter((l) => /hard to read/u.test(l));
function chartXml(file: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const parts = opened.ok ? packageParts(opened.doc) : [];
  return parts.filter((x) => /\/charts\/chart\d+\.xml$/u.test(x.name)).map((x) => x.xml?.text ?? "").join("\n");
}
/** The save's answer after the first line `find` matches is changed. */
async function saved(file: string, find: RegExp, to: (line: string) => string): Promise<{ exit: number; text: string }> {
  edit(file, 2, find, to);
  return ao("save", file);
}

describe("a chart on a dark panel", () => {
  it("has a ⚑ with the line that makes its words light, and none once that is written", async () => {
    const { file, text } = await deck(PANEL, ...chart(0.9));
    const flags = flagsOf(file);
    expect(flags).toHaveLength(1);
    expect(flags[0]).toMatch(
      /⚑ the words of its title, category axis, data labels, legend are hard to read, at 1\.\d to 1 against what is behind them where 4\.5 to 1 is the least: write a line `text colour: bg1` under it$/u,
    );
    expect(text).toContain(flags[0]?.trim());
    expect(deckSays(file).join("\n")).toMatch(/ chart words [0-9A-F]{6} on 14213D \(1\.\d to 1\) on slide 2/u);
    const mended = await saved(file, /^ {2}title: /u, (l) => `${l}\n  text colour: bg1`);
    expect(mended.exit, mended.text).toBe(0);
    expect(mended.text).toContain("text colour set to bg1");
    expect({ flags: flagsOf(file), deck: deckSays(file), ink: inkOf(linesOf(file)) }).toEqual({ flags: [], deck: [], ink: ["  text colour: bg1"] });
    expect(inkOf((await reread(file, 2)).split("\n"))).toEqual(["  text colour: bg1"]);
  });

  it("is made with light words where its lines say so", async () => {
    const { file } = await deck(PANEL, ...chart(0.9, ["text color: FFFFFF"]));
    expect({ flags: flagsOf(file), ink: inkOf(linesOf(file)) }).toEqual({ flags: [], ink: ["  text colour: FFFFFF"] });
  });

  it("is named once it is moved there", async () => {
    const { file } = await deck(PANEL.replace("x 0.60", "x 5.40"), ...chart(0.3).map((l) => l.replace("w 7.00", "w 4.80")));
    expect(flagsOf(file)).toEqual([]);
    const { exit } = await saved(file, /^\{[a-z0-9]+\} chart, /u, (l) => l.replace("x 0.30", "x 6.00"));
    expect(exit).toBe(0);
    expect(flagsOf(file).join("\n")).toContain("write a line `text colour: bg1` under it");
  });

  it("that came so has no ⚑, and is named in deck.md", async () => {
    const { file } = await deck(PANEL, ...chart(0.9));
    const came = copied(file, "Jars came.pptx");
    await ao("open", came);
    expect(flagsOf(came)).toEqual([]);
    expect(deckSays(came)).toHaveLength(1);
  });
});

it("names no chart on the light slide, or half on a panel", async () => {
  const { file } = await deck(PANEL.replace("w 7.60", "w 3.60"), ...chart(0.9), ...chart(8.4).map((l) => l.replace("w 7.00", "w 4.60")));
  expect({ flags: flagsOf(file).filter((l) => l.includes("hard to read")), deck: deckSays(file) }).toEqual({ flags: [], deck: [] });
});

describe("the line `text colour:` under a chart", () => {
  it("leaves labels inside the bars as they are", async () => {
    const { file } = await deck(...chart(0.9));
    await ao("close", file);
    const part = "/ppt/charts/chart1.xml" as PartName;
    writeFileSync(file, partsRewritten(readFileSync(file), () => [part], (xml) => xml.replaceAll('<c:dLblPos val="outEnd"/>', '<c:dLblPos val="inEnd"/>')));
    expect((await ao("open", file)).exit).toBe(0);
    const inside = (xml: string): string[] => xml.match(/<c:dLbls>.*?<\/c:dLbls>/gsu) ?? [];
    const before = inside(chartXml(file));
    expect(before.length).toBeGreaterThan(0);
    expect((await saved(file, /^ {2}title: /u, (l) => `${l}\n  text colour: accent2`)).exit).toBe(0);
    expect(inside(chartXml(file))).toEqual(before);
    expect(chartXml(file)).toMatch(/<c:legend>.*<a:schemeClr val="accent2"\/>.*<\/c:legend>/su);
  });

  /** Each text of the chart that is `words`, or the labels at its points, in the light colour. */
  const light = (xml: string): Record<string, boolean> => ({
    ...Object.fromEntries(
      ["Jars", "Quarter"].map((w) => {
        const title = (xml.match(/<c:title\b.*?<\/c:title>/gsu) ?? []).find((x) => x.includes(`<a:t>${w}</a:t>`));
        return [w, title?.includes('<a:schemeClr val="bg1"/>') === true && !title.includes('val="tx1"')];
      }),
    ),
    labels: (xml.match(/<c:dLbls>.*?<\/c:dLbls>/gsu) ?? []).some((x) => x.includes('<c:showVal val="1"/>') && x.includes('<a:schemeClr val="bg1"/>')),
    legend: /<c:legend>.*<a:schemeClr val="bg1"\/>.*<\/c:legend>/su.test(xml),
  });
  const NAMES = ['  axes "Quarter" / "Jars"', "  data labels", "  legend: bottom"];
  const ALL_LIGHT = { Jars: true, Quarter: true, labels: true, legend: true };

  it("holds for the axes' titles, labels and legend the same save puts on", async () => {
    const { file } = await deck(PANEL, ...chart(0.9, ["data labels: none", "legend: none"]));
    const asked = await saved(file, /^ {2}title: /u, (l) => [l, "  text colour: bg1", ...NAMES].join("\n"));
    expect(asked.exit, asked.text).toBe(0);
    expect(light(chartXml(file))).toEqual(ALL_LIGHT);
    expect({ flags: flagsOf(file), ink: inkOf(linesOf(file)) }).toEqual({ flags: [], ink: ["  text colour: bg1"] });
  });

  it("holds for those a later save puts on", async () => {
    const { file } = await deck(PANEL, ...chart(0.9, ["data labels: none", "legend: none", "text colour: bg1"]));
    const asked = await saved(file, /^ {2}title: /u, (l) => [l, ...NAMES].join("\n"));
    expect(asked.exit, asked.text).toBe(0);
    expect(light(chartXml(file))).toEqual(ALL_LIGHT);
    expect({ flags: flagsOf(file), ink: inkOf(linesOf(file)) }).toEqual({ flags: [], ink: ["  text colour: bg1"] });
  });

  it("holds for those of a new chart", async () => {
    const { file } = await deck(PANEL, ...chart(0.9, ["text colour: bg1", 'axes "Quarter" / "Jars"', "data labels", "legend: bottom"]));
    expect(light(chartXml(file))).toEqual(ALL_LIGHT);
    expect({ flags: flagsOf(file), ink: inkOf(linesOf(file)) }).toEqual({ flags: [], ink: ["  text colour: bg1"] });
  });

  it("goes back to the text's own colour once deleted", async () => {
    const { file } = await deck(PANEL, ...chart(0.9, ["text colour: bg1"]));
    edit(file, 2, /^ {2}text colour: bg1$/u, () => "  ");
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(text).toContain("text colour set to tx1");
    expect(inkOf(linesOf(file))).toEqual([]);
  });

  it("is told of a word that is no colour", async () => {
    const { file } = await deck(...chart(0.9));
    const { exit, text } = await saved(file, /^ {2}title: /u, (l) => `${l}\n  text colour: white`);
    expect(exit).not.toBe(0);
    expect(text).toContain('"white" is no colour: write six hex digits, or a theme colour such as accent1');
  });

  it("is what a colour typed on the chart's own line is answered with", async () => {
    const { file } = await deck(...chart(0.9));
    const { text } = await saved(file, /^\{[a-z0-9]+\} chart, /u, (l) => `${l} · words bg1`);
    expect(text).toContain("the colour of its words goes on a line under it, `text colour: bg1`");
  });
});
