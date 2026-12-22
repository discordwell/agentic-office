// A chart's axis, its categories' names and its legend stand where its lines say and where its bars do not cover
// them.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { chartXmlOf, withChartXml } from "./testing/chart-xml.ts";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("where the value axis starts", () => {
  /** One slide with a column chart of two bars close in value, 4,446 and 4,612, on the Office theme. */
  const crates = (): Uint8Array =>
    writePptx({
      title: "Crates",
      theme: {
        name: "Office",
        colors: {
          dk1: "000000",
          lt1: "FFFFFF",
          dk2: "44546A",
          lt2: "E7E6E6",
          accent1: "4472C4",
          accent2: "ED7D31",
          accent3: "A5A5A5",
          accent4: "FFC000",
          accent5: "5B9BD5",
          accent6: "70AD47",
          hlink: "0563C1",
          folHlink: "954F72",
        },
        major: "Calibri Light",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title Only",
          pieces: [
            {
              kind: "shape",
              name: "Title 1",
              ph: { type: "title", idx: 0 },
              body: { paras: [{ runs: [{ text: "Crates packed" }] }] },
            },
            { kind: "chart", name: "Chart 2", box: box(1, 1.8, 8, 5), chart: 0 },
          ],
        },
      ],
      charts: [
        {
          title: "Crates packed by season",
          categories: ["Spring", "Autumn"],
          series: [{ name: "Crates", values: [4446, 4612] }],
        },
      ],
      media: [],
    });

  /** The deck's chart with its value axis set to start at 4,000. */
  const startSet = (bytes: Uint8Array): Uint8Array =>
    partsRewritten(
      bytes,
      (d) => d.kept.flatMap((k) => (k.kind === "chart" ? [k.part] : [])),
      (xml) =>
        xml.replace(/(<c:valAx>[\s\S]*?<c:orientation val="minMax"\/>)/u, '$1<c:min val="4000"/>'),
    );

  /** The chart part's value axis's c:scaling. */
  function scalingOf(file: string): string {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const deck = opened.ok ? readDeck(opened.doc) : null;
    const part = deck?.ok === true ? deck.model.kept.find((k) => k.kind === "chart")?.part : null;
    const x = !opened.ok || part == null ? undefined : partXml(opened.doc, part);
    if (x?.ok !== true) throw new Error("the chart does not read");
    return /<c:valAx>[\s\S]*?(<c:scaling>[\s\S]*?<\/c:scaling>)/u.exec(x.xml.text)?.[1] ?? "";
  }

  const slide = (file: string): string => readFileSync(slidePath(file, 1), "utf8");

  const flagged = (text: string): string | undefined =>
    text.split("\n").find((l) => /⚑ the chart's scale starts/u.test(l));

  /** Slide 1's chart lines with `value axis: 0 to auto` in place of its value axis line, or added after its series. */
  function startsAtZero(file: string): void {
    const lines = slide(file).split("\n");
    const at = lines.findIndex((l) => /^ {2}value axis: /u.test(l));
    if (at >= 0) lines[at] = "  value axis: 0 to auto";
    else
      lines.splice(
        lines.findIndex((l) => /^ {2}series "/u.test(l)) + 1,
        0,
        "  value axis: 0 to auto",
      );
    writeFileSync(slidePath(file, 1), lines.join("\n"));
  }

  describe("a column chart whose value axis starts above zero", () => {
    it("shows a start the file sets on its line and in the flag, and the line changed moves it", async () => {
      const file = written("Deck.pptx", startSet(crates()));
      await ao("open", file);
      const before = slide(file);
      startsAtZero(file);
      await ao("save", file);
      expect({
        line: /^ {2}value axis: 4000 to auto$/mu.test(before),
        flag: flagged(before)?.includes("starts at 4000, not at zero") === true,
        scaling: scalingOf(file),
        after: flagged(slide(file)),
      }).toEqual({
        line: true,
        flag: true,
        scaling: '<c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling>',
        after: undefined,
      });
    });
  });
});

describe("the categories' names", () => {
  /** A chart of this kind and these values on slide 2. */
  async function charted(values: string, kind = "column"): Promise<string> {
    const { file } = await newDeck(
      [
        '# slide · layout "Title and Content"',
        "title: Quince picked",
        `content: chart ${kind}`,
        "  categories: 2031 · 2032 · 2033",
        `  series "Change": ${values}`,
        "  alt: Change",
      ].join("\n"),
    );
    return file;
  }

  const labelsAt = (file: string): string | null =>
    /<c:catAx>.*?<c:tickLblPos\b[^>]*\bval="(\w+)"/su.exec(chartXmlOf(file))?.[1] ?? null;

  const text = (file: string): string => readFileSync(slidePath(file, 2), "utf8");

  const values = (file: string, to: string): void =>
    edit(file, 2, /^ {2}series "Change"/u, (l) => l.replace(/: .*? · colour/u, `: ${to} · colour`));

  /** `line` put under the chart's series. */
  const added = (file: string, line: string): void =>
    writeFileSync(slidePath(file, 2), text(file).replace(/^ {2}series .*$/mu, (l) => `${l}\n  ${line}`));

  async function saved(file: string): Promise<string> {
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    return s.text;
  }

  describe("the categories' names of a chart", () => {
    it.each(["column"])("go to the low end of a %s chart that first gets a value below zero", async (kind) => {
      const file = await charted("6 · 9 · 4", kind);
      expect(labelsAt(file)).toBe("nextTo");
      expect(text(file)).not.toMatch(/^ {2}labels: /mu);
      values(file, "-12 · 9 · 4");
      const receipt = await saved(file);
      expect(labelsAt(file)).toBe("low");
      expect(receipt).toMatch(/categories' names now stand at .* `labels: low`/u);
      expect(text(file)).toMatch(/^ {2}labels: low$/mu);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("stand where a labels line put under the chart says, and at the axis again once it is deleted", async () => {
      const file = await charted("6 · 9 · 4");
      added(file, "labels: low");
      expect(await saved(file)).toContain("categories' names set at the low end");
      expect(labelsAt(file)).toBe("low");
      edit(file, 2, /^ {2}labels: low$/u, () => "  labels: high");
      await saved(file);
      expect(labelsAt(file)).toBe("high");
      writeFileSync(slidePath(file, 2), text(file).replace(/^ {2}labels: high\n/mu, ""));
      await saved(file);
      expect(labelsAt(file)).toBe("nextTo");
    });

    it("stand where a new chart's line says", async () => {
      const { file, saved: receipt } = await newDeck(
        '# slide · layout "Title and Content"\ntitle: Quince picked\ncontent: chart column\n  categories: 2031 · 2032\n  series "Change": 6 · 9\n  labels: low\n  alt: Change',
      );
      expect(receipt).not.toContain("ot written");
      expect(labelsAt(file)).toBe("low");
    });
  });

  describe("a labels line that is no place for them", () => {
    it.each([
      ["none", "labels: low"],
    ])("%s is not written, and is told what to write", async (said, write) => {
      const file = await charted("6 · 9 · 4");
      added(file, `labels: ${said}`);
      const s = await ao("save", file);
      expect(s.exit).toBe(1);
      expect(s.text).toContain(write);
      expect(labelsAt(file)).toBe("nextTo");
    });

    it("of a pie, which has no axis, is named as one the chart does not take", async () => {
      const file = await charted("6 · 9 · 4", "pie");
      added(file, "labels: low");
      const s = await ao("save", file);
      expect(s.exit).toBe(1);
      expect(s.text).toMatch(/a pie has no axis|draws no category axis/u);
    });
  });
});

describe("the legend", () => {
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
      ["line", "Top right", "tr"],
    ])("puts a %s chart's legend at the %s", async (kind, side, pos) => {
      const { file, exit, text } = await charted(kind, ...TWO.slice(0, kind === "pie" ? 1 : 2), `  legend: ${side}`);
      expect({ exit, side: sideOf(file), line: lineOf(file) }, text).toEqual({ exit: 0, side: pos, line: side.toLowerCase() });
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });
  });

  describe("a new chart's look", () => {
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
  });
});
