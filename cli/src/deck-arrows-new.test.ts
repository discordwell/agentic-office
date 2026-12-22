// A new connector is one short line, `arrow from {a} to {b}`: glued to both pieces at the sides a person would choose,
// in the look of the slide's other connectors, its words beside it; an end may name a box the same save makes, by its
// words. An arrow's own line leads it elsewhere and draws it otherwise, and one that names no piece is not written.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { anchorAt, beside, chartOpened, connectorsIn, joined, lineIn, step } from "./testing/flow-chart.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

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

it("turns to a box that stands in no line with the first, and draws a deck's first arrow 2 points wide in the first accent", async () => {
  const file = await chartOpened([step("card the wool", 1, 2), step("dry it flat", 4, 4)]);
  const [a, b] = [at(file, "card the wool"), at(file, "dry it flat")];
  expect((await added(file, `arrow from ${a} to ${b}`)).exit).toBe(0);
  const [xml = ""] = connectorsIn(file);
  expect(xml).toMatch(/prst="bentConnector[23]"/u);
  expect(xml).toContain('<a:ln w="25400"><a:tailEnd type="triangle"/></a:ln>');
  expect(xml).toContain('<a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef>');
  expect(await lineIn(file, /^\{\w+\} arrow /u)).toMatch(/^arrow from \{\w+\} (?:right|bottom) to \{\w+\} (?:left|top) · .* · elbow$/u);
});

it("joins a box the same save makes, named by its words", async () => {
  const file = await four();
  const c = at(file, "roll the mat");
  const { exit, text } = await added(
    file,
    `rounded rectangle · x 7.00 y 4.00 w 1.60 h 0.80: trim: the edge\narrow from ${c} to "trim: the edge"`,
  );
  expect(text).not.toContain("Not written");
  expect(exit).toBe(0);
  const made = at(file, "trim: the edge");
  expect(made).not.toBe("");
  expect(await lineIn(file, / x 7\.80 /u)).toBe(`arrow from ${c} bottom to ${made} top · x 7.80 y 2.80 w 0.00 h 1.20${DRAWN}`);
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

it("puts the first words of a slide's arrows in a box as wide as they are, at the size of the boxes' own", async () => {
  const file = await four();
  const [b, d] = [at(file, "wet the felt"), at(file, "dry it flat")];
  expect((await added(file, `arrow from ${b} to ${d}: if it is wet`)).text).not.toContain("Not written");
  const [, x = "", w = ""] = /^text box · x (\S+) y \S+ w (\S+) h /u.exec(await lineIn(file, /: if it is wet$/u)) ?? [];
  expect(Number(x)).toBeCloseTo(4.8, 1);
  expect(Number(w)).toBeGreaterThan(0.7);
  expect(Number(w)).toBeLessThan(1.2);
  expect(deckPart(file, "/ppt/slides/slide1.xml")).toMatch(/<a:rPr [^>]*sz="1200"[^>]*>(?:(?!<a:t>)[^])*<a:t>if it is wet/u);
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

it("names an end it cannot join, once, with the words to write", async () => {
  const file = await chartOpened([step("card the wool", 1, 2), step("card the wool", 4, 2), step("dry it flat", 4, 4)]);
  const d = at(file, "dry it flat");
  const { exit, text } = await added(file, `arrow from "card the wool" to ${d}\narrow from "comb it" to ${d}\narrow from ${d}`);
  expect(exit).toBe(1);
  expect(text).toMatch(/2 pieces of this slide hold the words "card the wool", \{\w+\} and \{\w+\}: name the one by its anchor/u);
  expect(text).toContain('no piece of this slide holds the words "comb it"');
  expect(text).toContain("a new arrow joins two pieces, and this line names one");
  expect(connectorsIn(file)).toHaveLength(0);
  expect(readFileSync(slidePath(file, 1), "utf8")).toContain('arrow from "comb it" to');
});

it("draws arrows that chain new boxes in the save that makes the boxes, each box named by its words", async () => {
  const file = await chartOpened([step("card the wool", 1, 2)]);
  pieceAdded(
    file,
    1,
    [
      "rounded rectangle · x 4.00 y 2.00 w 1.60 h 0.80: lay the batt",
      "rounded rectangle · x 7.00 y 2.00 w 1.60 h 0.80: wet the felt",
      'arrow from "card the wool" to "lay the batt"',
      'arrow from "lay the batt" to "wet the felt": by noon',
    ].join("\n"),
  );
  const { exit, text } = await ao("save", file);
  expect(text).toContain('an arrow added from "lay the batt" to "wet the felt", with "by noon" beside it');
  expect(text).not.toMatch(/Not written|@piece/u);
  expect(exit).toBe(0);
  expect(connectorsIn(file)).toHaveLength(2);
});
