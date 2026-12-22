// An arrow named by the pieces it joins is glued to both, drawn as the slide's own arrows are, and led elsewhere by
// its line.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import {
  anchorAt,
  beside,
  chartOpened,
  connectorsIn,
  joined,
  lineIn,
  step,
} from "./testing/flow-chart.ts";
import { newDeck } from "./testing/new-deck.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("new arrows", () => {
  const LOOK = '<a:ln w="19050"><a:solidFill><a:srgbClr val="7F6000"/></a:solidFill><a:tailEnd type="stealth"/></a:ln>';

  /** That look as an arrow's line shows it. */
  const DRAWN = " · outline 1.5 pt 7F6000";

  /** Three boxes in a row and one under the second, an arrow from the first to the second. */
  const four = (): Promise<string> =>
    chartOpened([
      step("card the wool", 1, 2),
      step("wet the felt", 4, 2),
      step("roll the mat", 7, 2),
      step("dry it flat", 4, 4),
      joined("card the wool", "wet the felt", [2.6, 2.4, 1.4, 0], { look: LOOK }),
    ]);

  const added = async (file: string, line: string): Promise<{ exit: number; text: string }> => {
    pieceAdded(file, 1, line);
    return ao("save", file);
  };

  const at = (file: string, words: string): string => anchorAt(file, new RegExp(`: ${words}$`, "u"));

  const gluedTo = (xml: string | undefined): (string | undefined)[] =>
    ["stCxn", "endCxn"].map((e) => new RegExp(`<a:${e} id="(\\d+)"`, "u").exec(xml ?? "")?.[1]);

  it("draws an arrow between two boxes at the sides that face each other, in the slide's own look", async () => {
    const file = await four();
    const [b, c, d] = [at(file, "wet the felt"), at(file, "roll the mat"), at(file, "dry it flat")];
    const { exit, text } = await added(file, `arrow from ${b} to ${c}\narrow from ${b} to ${d}`);
    expect(text).toContain(`an arrow added from ${b} to ${c}`);
    expect(exit).toBe(0);
    expect(await lineIn(file, / to \{\w+\} left · x 5\.60/u)).toBe(`arrow from ${b} right to ${c} left · x 5.60 y 2.40 w 1.40 h 0.00${DRAWN}`);
    expect(await lineIn(file, / bottom to /u)).toBe(`arrow from ${b} bottom to ${d} top · x 4.80 y 2.80 w 0.00 h 1.20${DRAWN}`);
    const [own, right, down] = connectorsIn(file);
    expect(own).toContain(LOOK);
    for (const xml of [right, down]) {
      expect(xml).toContain(LOOK);
      expect(xml).toContain('<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>');
    }
    expect(gluedTo(right)[0]).toBe(gluedTo(own)[1]);
    expect(gluedTo(down)[0]).toBe(gluedTo(own)[1]);
  });

  it("leaves a decision at a point no other arrow leaves it by, with its words beside it", async () => {
    const file = await chartOpened([
      step("is it even", 4, 2, "diamond"),
      step("roll the mat", 7, 2),
      step("card again", 4, 4),
      step("wet the felt", 1, 2),
      joined("wet the felt", "is it even", [2.6, 2.4, 1.4, 0], { look: LOOK }),
      joined("is it even", "roll the mat", [5.6, 2.4, 1.4, 0], { look: LOOK }),
      beside("Yes", 5.65, 2.08),
    ]);
    const [q, no] = [at(file, "is it even"), at(file, "card again")];
    const { exit, text } = await added(file, `arrow from ${q} to ${no}: No`);
    expect(text).not.toContain("Not written");
    expect(exit).toBe(0);
    expect(text).toContain('with "No" beside it');
    expect(await lineIn(file, / bottom to /u)).toContain(`arrow from ${q} bottom to ${no} top · x 4.80 y 2.80 w 0.00 h 1.20`);
    // Right of the run that goes down, near the decision.
    const [, x = "", y = ""] = /^text box · x (\S+) y (\S+) w 0\.50 h 0\.30 /u.exec(await lineIn(file, /: No$/u)) ?? [];
    expect(Number(x)).toBeGreaterThanOrEqual(4.8);
    expect(Number(x)).toBeLessThan(5);
    expect(Number(y)).toBeGreaterThanOrEqual(2.8);
    expect(Number(y)).toBeLessThan(3.2);
  });

  it("draws it as its line says: an elbow, dashed, in a colour and a width, with a head at each end or none", async () => {
    const file = await four();
    const [a, c, d] = [at(file, "card the wool"), at(file, "roll the mat"), at(file, "dry it flat")];
    const out = await added(
      file,
      `double arrow from ${a} bottom to ${d} left · elbow · dashed · outline 3 pt C00000\nline from ${c} to ${d} right · dotted`,
    );
    expect(out.exit).toBe(0);
    const [, both = "", none = ""] = connectorsIn(file);
    expect(both).toContain('<a:ln w="38100"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:prstDash val="dash"/>');
    expect(both.match(/<a:(?:head|tail)End type="stealth"\/>/gu)).toHaveLength(2);
    expect(both).toContain('prst="bentConnector2"');
    expect(none).not.toMatch(/<a:(?:head|tail)End/u);
    expect(none).toContain('<a:prstDash val="sysDot"/>');
    expect(await lineIn(file, /double arrow/u)).toMatch(/^double arrow from \{\w+\} bottom to \{\w+\} left · .* · elbow · dashed · outline 3 pt C00000$/u);
  });

  it("leads an arrow that stands to another box, drawn anew, its other end as it was", async () => {
    const file = await four();
    const [a, d] = [at(file, "card the wool"), at(file, "dry it flat")];
    const arrow = anchorAt(file, / arrow from /u);
    edit(file, 1, / arrow from /u, (l) => l.replace(/ to \{\w+\} left/u, ` to ${d}`));
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(0);
    expect(text).toContain(`${arrow} is now arrow from ${a} to ${d}`);
    const line = await lineIn(file, /arrow from/u);
    expect(line).toMatch(/\} right to \{\w+\} (?:left|top) · .* · elbow · outline 1\.5 pt 7F6000$/u);
    expect(line).toContain(`arrow from ${a} right to ${d} `);
    expect(connectorsIn(file)[0]).toContain(LOOK);
    expect(anchorAt(file, / arrow from /u)).toBe(arrow);
    edit(file, 1, / arrow from /u, (l) => `${l.replace("arrow from", "line from").replace(" · elbow", "")} · dashed`);
    expect((await ao("save", file)).exit).toBe(0);
    expect(await lineIn(file, / x .* · dashed · outline /u)).toMatch(/^line from /u);
    expect(connectorsIn(file)[0]).toContain('prst="straightConnector1"');
  });
});

describe("to a card the same save makes", () => {
  const CARDS = ["pieces · row · x 0.60 y 2.00 w 12.00 h 1.60", "  - heading: Sow", "    text: in rows", "  - heading: Lift", "    text: in May"];

  let file = "";

  beforeEach(async () => {
    file = written("Leek year.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
  });

  const slide = (name: string, lines: readonly string[]): void =>
    writeFileSync(join(`${file}.ao`, "slides", name), `${['# slide · layout "Title Only"', "title: Leeks", ...lines].join("\n")}\n`);

  /** The connectors of slide 2, each with the words of the boxes it is glued to. */
  function arrows(): string[][] {
    const xml = deckPart(file, "/ppt/slides/slide2.xml");
    const words = new Map(
      [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map(([s]) => [/ id="(\d+)"/u.exec(s)?.[1], /<a:t>([^<]*)</u.exec(s)?.[1]] as const),
    );
    return [...xml.matchAll(/<p:cxnSp>.*?<\/p:cxnSp>/gsu)].map(([x]) =>
      ["stCxn", "endCxn"].map((e) => words.get(new RegExp(`<a:${e} id="(\\d+)"`, "u").exec(x)?.[1]) ?? ""),
    );
  }

  describe("an arrow between two cards of the same save", () => {
    it("is drawn on a new slide", async () => {
      slide("01a.md", [...CARDS, 'arrow from "Sow" to "Lift": then']);
      const s = await ao("save", file);
      expect(s.text).not.toContain("Not written");
      expect(s.exit).toBe(0);
      expect(arrows()).toEqual([["Sow", "Lift"]]);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("is drawn on a slide that stands, from a box it has too", async () => {
      slide("01a.md", ["text box · x 0.60 y 5.00 w 3.00 h 0.50: Rake the bed"]);
      expect((await ao("save", file)).exit).toBe(0);
      pieceAdded(file, 2, [...CARDS, 'arrow from "Rake the bed" to "Sow"', 'arrow from "Sow" to "Lift"'].join("\n"));
      const s = await ao("save", file);
      expect(s.text).not.toContain("Not written");
      expect(s.exit).toBe(0);
      expect(arrows().sort()).toEqual([["Rake the bed", "Sow"], ["Sow", "Lift"]]);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });
  });
});

describe("over a step put between its two", () => {
  it("says what to write for an arrow over a step put between the two it joins", async () => {
    const { file } = await newDeck(
      '# slide · layout "Title Only"\ntitle: Three jobs\npieces · row\n  - heading: Wash\n    text: Jars washed\n  - heading: Fill\n    text: Jars filled',
    );
    const path = slidePath(file, 2);
    const text = (): string => readFileSync(path, "utf8");
    const [wash, fill] = [...text().matchAll(/^ {2}\{([a-z0-9]+)\} rounded rectangle/gmu)].map((m) => m[1] ?? "");
    writeFileSync(path, text().replace(/^notes /mu, () => `arrow from {${wash}} to {${fill}}\nnotes `));
    expect((await ao("save", file)).exit).toBe(0);
    writeFileSync(path, text().replace(/^( +\{[a-z0-9]+\} Jars washed)$/mu, (l) => `${l}\n  rounded rectangle\n    **Rinse**\n    Jars rinsed`));
    const save = await ao("save", file);
    const said = /or, where \{([a-z0-9]+)\} is a step between the two, delete it and write `(arrow from [^`]+)` and `(arrow from [^`]+)`/u.exec(save.text);
    expect(said, save.text).not.toBeNull();
    const [, rinse = "", one = "", two = ""] = said ?? [];
    expect([one, two]).toEqual([`arrow from {${wash}} to {${rinse}}`, `arrow from {${rinse}} to {${fill}}`]);
    writeFileSync(path, text().replace(/^ *\{[a-z0-9]+\} arrow from .*$/mu, () => `${one}\n${two}`));
    const last = await ao("save", file);
    expect(last.exit, last.text).toBe(0);
    expect(last.text).not.toContain("runs through");
    expect(text().match(/\} arrow from /gu)).toHaveLength(2);
  });
});

describe("typed again with no anchors", () => {
  /** A deck whose second slide is a row of three cards, an arrow from the first to the second and one on to the third. */
  async function row(): Promise<{ file: string; path: string }> {
    const file = written("Beds.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    writeFileSync(
      join(`${file}.ao`, "slides", "01a.md"),
      ['# slide · layout "Title Only"', "title: Beds", "pieces · row · x 0.60 y 1.85 w 12.00 h 1.40", "  - heading: Dig", "  - heading: Rake", "  - heading: Plant", 'arrow from "Dig" to "Rake"', 'arrow from "Rake" to "Plant"', ""].join("\n"),
    );
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    return { file, path: slidePath(file, 2) };
  }

  const joins = (file: string): string[] =>
    [...deckPart(file, "/ppt/slides/slide2.xml").matchAll(/<a:(?:st|end)Cxn id="(\d+)"/gu)].map((m) => m[1] ?? "");

  it.each([
    ["alone", /\{\w+\}/gu],
  ] as const)("keeps both arrows where every anchor of the slide is taken off, %s", async (_, anchors) => {
    const { file, path } = await row();
    const [was, ends] = [readFileSync(path, "utf8"), joins(file)];
    expect(ends).toHaveLength(4);
    const [head = "", ...rest] = was.split("\n");
    writeFileSync(path, [head, ...rest.map((l) => l.replace(anchors, ""))].join("\n").replace("Plant", "Sow"));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toMatch(/^Saved Beds\.pptx: 1 change written\.$/mu);
    expect(joins(file)).toEqual(ends);
    expect(readFileSync(path, "utf8")).toBe(was.replace("Plant", "Sow"));
  });
});
