// Room for a lane or a step on a slide is one line, `everything below y 4.00 moves down 1.30`: all that stands past the
// place goes, its arrows with it, a panel that holds what goes grows, and the title stays. Pieces moved by one step are
// one entry of the receipt, whoever wrote their figures, and a new band with no words takes the look of the last band,
// but for the colours its own line gives.
import { readFileSync } from "node:fs";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { anchorAt, chartOpened, joined, lineIn, step } from "./testing/flow-chart.ts";
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const band = (name: string, y: number, h: number, fill: string, text?: string): GPiece => ({
  kind: "shape",
  name,
  geom: "rect",
  fill: { rgb: fill },
  box: box(text === undefined ? 0.5 : 0.6, y, text === undefined ? 9 : 0.8, h),
  ...(text === undefined ? {} : { body: { paras: [{ runs: [{ text, size: 12 }] }] } }),
});

/** Two lanes in a panel, a head and two steps in each, an arrow from the first lane to the second and one in it. */
const lanes = (): Promise<string> =>
  chartOpened([
    band("Panel", 1.9, 3.6, "FFFFFF"),
    band("Lane 1", 2, 1.6, "E8F0E4"),
    band("Lane 2", 3.8, 1.6, "DDE7F3"),
    band("Head 1", 2, 1.6, "4A6B3A", "Carders"),
    band("Head 2", 3.8, 1.6, "2F4B6E", "Fullers"),
    step("card the wool", 2, 2.4),
    step("lay the batt", 5, 2.4),
    step("wet the felt", 5, 4.2),
    step("roll the mat", 7.4, 4.2),
    joined("card the wool", "lay the batt", [3.6, 2.8, 1.4, 0]),
    joined("lay the batt", "wet the felt", [5.8, 3.2, 0, 1], { sites: [2, 0] }),
    joined("wet the felt", "roll the mat", [6.6, 4.6, 0.8, 0]),
  ]);
const boxAt = async (file: string, find: RegExp): Promise<string> =>
  / · (x \S+ y \S+ w \S+ h \S+)/u.exec(await lineIn(file, find))?.[1] ?? "";
const fillAt = (file: string, y: number): string =>
  new RegExp(`<a:off x="457200" y="${y * 914400}"/>(?:(?!</p:sp>)[^])*?srgbClr val="(\\w+)"`, "u").exec(deckPart(file, "/ppt/slides/slide1.xml"))?.[1] ?? "";

it("moves all below a place down with its arrows, and grows the panel that holds it", async () => {
  const file = await lanes();
  const [roll, wet] = [anchorAt(file, /: roll the mat$/u), anchorAt(file, /: wet the felt$/u)];
  pieceAdded(file, 1, "everything below y 3.80 moves down 1.30");
  // A piece whose own line gives it another place goes there.
  edit(file, 1, /: roll the mat$/u, (l) => l.replace("y 4.20", "y 5.40"));
  const { exit, text } = await ao("save", file);
  expect(text).toMatch(/01-\w+\.md: 3 pieces moved down 1\.30 in: \{\w+\}, \{\w+\}, \{\w+\}$/mu);
  expect(text).toContain(`${roll} moved to x 7.40 y 5.40`);
  expect(text).not.toContain(`${wet} moved to`);
  expect(text).toContain("2 arrows follow the pieces they join");
  expect(exit).toBe(0);
  expect(readFileSync(slidePath(file, 1), "utf8")).not.toContain("everything");
  expect(await boxAt(file, /: wet the felt$/u)).toBe("x 5.00 y 5.50 w 1.60 h 0.80");
  expect(await boxAt(file, /: lay the batt$/u)).toBe("x 5.00 y 2.40 w 1.60 h 0.80");
  expect(await boxAt(file, /rectangle · x 0\.50 y 1\.90/u)).toBe("x 0.50 y 1.90 w 9.00 h 4.90");
  expect(await boxAt(file, / bottom to \{\w+\} top/u)).toBe("x 5.80 y 3.20 w 0.00 h 2.30");
});

it("moves what is right of a place to the right, and what is below another down, in one save", async () => {
  const file = await lanes();
  const title = await lineIn(file, /\} title /u);
  pieceAdded(file, 1, "everything right of x 5.00 moves right by 1.00 in\neverything below y 3.80 moves down 0.50");
  expect((await ao("save", file)).exit).toBe(0);
  expect(await boxAt(file, /: lay the batt$/u)).toBe("x 6.00 y 2.40 w 1.60 h 0.80");
  expect(await boxAt(file, /: wet the felt$/u)).toBe("x 6.00 y 4.70 w 1.60 h 0.80");
  expect(await boxAt(file, /: Fullers$/u)).toBe("x 0.60 y 4.30 w 0.80 h 1.60");
  expect(await boxAt(file, /rectangle · x 0\.50 y 1\.90/u)).toBe("x 0.50 y 1.90 w 10.00 h 4.10");
  expect(await lineIn(file, /\} title /u)).toBe(title);
});

it("puts a lane in where the rest made room, its band in the look of a band with no words", async () => {
  const file = await lanes();
  pieceAdded(
    file,
    1,
    "everything below y 3.80 moves down 1.80\nrectangle · x 0.50 y 3.80 w 9.00 h 1.60\nrectangle · x 0.60 y 3.80 w 0.80 h 1.60: Dyers",
  );
  const { exit, text } = await ao("save", file);
  expect(text).not.toContain("Not written");
  expect(exit).toBe(0);
  expect(await boxAt(file, /: Dyers$/u)).toBe("x 0.60 y 3.80 w 0.80 h 1.60");
  expect(fillAt(file, 3.8)).toBe("DDE7F3");
  expect(fillAt(file, 5.6)).toBe("DDE7F3");
});

it("gives a lane put in the colours its lines write, in the save that makes it", async () => {
  const file = await lanes();
  pieceAdded(
    file,
    1,
    "everything below y 3.80 moves down 1.80\nrectangle · x 0.50 y 3.80 w 9.00 h 1.60 · fill F6E7D2\nrectangle · x 0.60 y 3.80 w 0.80 h 1.60 · words FFFDF5 on 7A4B21 · text 14 pt: Dyers",
  );
  const { exit, text } = await ao("save", file);
  expect(text).not.toContain("Not written");
  expect(exit).toBe(0);
  expect(fillAt(file, 3.8)).toBe("F6E7D2");
  expect(await lineIn(file, /: Dyers$/u)).toMatch(/ x 0\.60 y 3\.80 w 0\.80 h 1\.60 .*text 14 pt.* words FFFDF5 on 7A4B21/u);
  expect(fillAt(file, 5.6)).toBe("DDE7F3");
});

it("names what a save sets on no shape on a new band's line", async () => {
  const file = await lanes();
  pieceAdded(file, 1, "rectangle · x 0.50 y 5.60 w 9.00 h 1.60 · cell fills row 1 F6E7D2");
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(1);
  expect(text).toContain('"cell fills row 1 F6E7D2" is no fact of its line');
});

it("names a place nothing stands past, a line it cannot read so, and the line an arrow is made by", async () => {
  const file = await lanes();
  const before = deckPart(file, "/ppt/slides/slide1.xml");
  pieceAdded(
    file,
    1,
    "everything below y 7.00 moves down 1.30\neverything below the first lane goes down\nconnector · x 3.60 y 2.80 w 1.40 h 0.00",
  );
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(1);
  expect(text).toContain("no piece of this slide stands whole below y 7.00, so nothing moves");
  expect(text).toContain("is read as `everything below y 5.00 moves down 1.30`");
  expect(text).toContain("write `arrow from {…} to {…}` in its place, with the anchors of the two pieces it joins");
  expect(deckPart(file, "/ppt/slides/slide1.xml")).toBe(before);
});

it("tells pieces moved by one step in one entry where each line's own figures moved it", async () => {
  const file = await lanes();
  for (const w of ["card the wool", "lay the batt", "wet the felt"])
    edit(file, 1, new RegExp(`: ${w}$`, "u"), (l) => l.replace(/ x (\S+) /u, (_, x: string) => ` x ${(Number(x) + 0.2).toFixed(2)} `));
  const { text } = await ao("save", file);
  expect(text).toContain("3 changes written");
  expect(text).toMatch(/: 3 pieces moved right 0\.20 in: \{\w+\}, \{\w+\}, \{\w+\}$/mu);
  expect(text).not.toContain("moved to x");
});
