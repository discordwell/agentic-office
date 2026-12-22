// A piece a slide's lines move or size takes the connectors glued to it along, as PowerPoint does when a person drags
// it: each end stays at the site it is glued at, a straight one, an elbow and a curve are drawn anew between the two,
// and the words beside one go with it. The receipt counts them once; a connector's line says what it joins, and a box
// typed on it is not read, as it goes where the pieces it joins go.
import { readFileSync } from "node:fs";
import { box } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { anchorAt, beside, chartOpened, connectorsIn, joined, lineIn, step } from "./testing/flow-chart.ts";

afterEach(removeCopies);

const CONNECTOR = /^\{\w+\} (?:connector|arrow|double arrow|line)\b/u;
const glueOf = (xml: string | undefined): readonly string[] => xml?.match(/<a:(?:st|end)Cxn [^>]*>/gu) ?? [];

/** Two boxes, an arrow from the right side of the first to the left side of the second. */
const two = (more: Parameters<typeof joined>[3] = {}): Promise<string> =>
  chartOpened([
    step("card the wool", 1, 2.3),
    step("wet the felt", 4, 2.3),
    joined("card the wool", "wet the felt", [2.6, 2.7, 1.4, 0], more),
  ]);

it("says on a connector's line which pieces it joins, by which sides, and which way it points", async () => {
  const file = await two();
  const [a, b] = [anchorAt(file, /card the wool/u), anchorAt(file, /wet the felt/u)];
  expect(await lineIn(file, CONNECTOR)).toBe(`arrow from ${a} right to ${b} left · x 2.60 y 2.70 w 1.40 h 0.00 · outline 1.5 pt accent1`);
  const head = (end: string): string => `<a:ln w="12700"><a:${end} type="triangle"/></a:ln>`;
  expect(await lineIn(await two({ look: head("headEnd") }), CONNECTOR)).toMatch(/^arrow from \{\w+\} left to \{\w+\} right · /u);
  expect(await lineIn(await two({ look: '<a:ln w="12700"/>' }), CONNECTOR)).toMatch(/^line from \{\w+\} right to \{\w+\} left · /u);
});

it("follows a box moved down, glued as it was, and is counted and not listed", async () => {
  const file = await two();
  const glue = glueOf(connectorsIn(file)[0]);
  edit(file, 1, /wet the felt/u, (l) => l.replace("y 2.30", "y 3.30"));
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(0);
  expect(text).toContain("1 arrow follows the pieces it joins");
  expect(text).not.toContain(anchorAt(file, CONNECTOR));
  expect(await lineIn(file, CONNECTOR)).toContain(" · x 2.60 y 2.70 w 1.40 h 1.00");
  expect(glueOf(connectorsIn(file)[0])).toEqual(glue);
});

it("turns with a box moved to its other side, and goes to the side of a box that is sized", async () => {
  const file = await two();
  edit(file, 1, /card the wool/u, (l) => l.replace("x 1.00 y 2.30", "x 7.00 y 3.30"));
  expect((await ao("save", file)).exit).toBe(0);
  // From the first box's right side, x 8.60 y 3.70, back up to the second's left side, x 4.00 y 2.70.
  expect(await lineIn(file, CONNECTOR)).toContain(" · x 4.00 y 2.70 w 4.60 h 1.00");
  expect(connectorsIn(file)[0]).toContain('<a:xfrm flipH="1" flipV="1">');
  edit(file, 1, /card the wool/u, (l) => l.replace("x 7.00 y 3.30 w 1.60 h 0.80", "x 1.00 y 2.30 w 2.00 h 1.20"));
  expect((await ao("save", file)).exit).toBe(0);
  expect(await lineIn(file, CONNECTOR)).toContain(" · x 3.00 y 2.70 w 1.00 h 0.20");
});

it("draws an elbow anew with the turns its two sides now need", async () => {
  const file = await two({ geom: "bentConnector3" });
  edit(file, 1, /wet the felt/u, (l) => l.replace("y 2.30", "y 3.30"));
  expect((await ao("save", file)).exit).toBe(0);
  expect(await lineIn(file, CONNECTOR)).toMatch(/ · x 2\.60 y 2\.70 w 1\.40 h 1\.00 · elbow · outline 1\.5 pt accent1$/u);
  expect(connectorsIn(file)[0]).toContain('prst="bentConnector3"');
  // The second box behind the first and below it: a quarter inch out, half way down the gap between them, a quarter
  // inch past the second's left side.
  edit(file, 1, /wet the felt/u, (l) => l.replace("x 4.00 y 3.30", "x 0.50 y 4.30"));
  expect((await ao("save", file)).exit).toBe(0);
  const xml = connectorsIn(file)[0] ?? "";
  expect(await lineIn(file, CONNECTOR)).toContain(" · x 0.50 y 2.70 w 2.10 h 2.00 · elbow");
  expect(xml).toContain('prst="bentConnector5"');
  expect(xml).toContain('<a:xfrm flipH="1">');
  const adjusts = [...xml.matchAll(/fmla="val (-?\d+)"/gu)].map((m) => Number(m[1]));
  // 0.25 of 2.10 in before the start, (3.70 - 2.70) of 2.00 in down, 2.35 of 2.10 in across.
  [-11_905, 50_000, 111_905].forEach((v, i) => expect(Math.abs((adjusts[i] ?? 0) - v)).toBeLessThanOrEqual(2));
});

it("keeps the turn a person gave an elbow when both its boxes move alike", async () => {
  const file = await two({ geom: "bentConnector3", adjusts: [20_000] });
  edit(file, 1, /card the wool/u, (l) => l.replace("y 2.30", "y 4.30"));
  edit(file, 1, /wet the felt/u, (l) => l.replace("y 2.30", "y 4.30"));
  expect((await ao("save", file)).exit).toBe(0);
  expect(await lineIn(file, CONNECTOR)).toContain(" · x 2.60 y 4.70 w 1.40 h 0.00");
  expect(connectorsIn(file)[0]).toContain('fmla="val 20000"');
});

it("takes the words beside it along", async () => {
  const file = await chartOpened([
    step("card the wool", 1, 2.3),
    step("wet the felt", 4, 2.3),
    joined("card the wool", "wet the felt", [2.6, 2.7, 1.4, 0]),
    beside("dry", 3, 2.38),
  ]);
  edit(file, 1, /card the wool/u, (l) => l.replace("y 2.30", "y 3.80"));
  edit(file, 1, /wet the felt/u, (l) => l.replace("y 2.30", "y 3.80"));
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(0);
  expect(text).toContain("1 arrow follows the pieces it joins, and the words beside one");
  expect(await lineIn(file, /: dry$/u)).toContain(" · x 3.00 y 3.88 w 0.50 h 0.30 ");
});

it("does not read a box typed for it: said once beside a move of what it joins, and not written alone", async () => {
  const file = await chartOpened([
    step("card the wool", 1, 2.3),
    step("wet the felt", 4, 2.3),
    step("roll the mat", 7, 2.3),
    joined("card the wool", "wet the felt", [2.6, 2.7, 1.4, 0]),
    joined("wet the felt", "roll the mat", [5.6, 2.7, 1.4, 0]),
  ]);
  const down = (y: string) => (l: string) => l.replace("y 2.30", `y ${y}`);
  edit(file, 1, /card the wool/u, down("4.30"));
  edit(file, 1, /wet the felt/u, down("4.30"));
  edit(file, 1, /roll the mat/u, down("4.30"));
  edit(file, 1, / · x 2\.60 y 2\.70/u, (l) => l.replace("y 2.70", "y 4.65"));
  edit(file, 1, / · x 5\.60 y 2\.70/u, (l) => l.replace("y 2.70", "y 4.70"));
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(0);
  expect(text.match(/the box typed for an arrow is not read: it goes where the pieces it joins go/gu)).toHaveLength(1);
  expect(await lineIn(file, / x 2\.60 /u)).toContain(" · x 2.60 y 4.70 w 1.40 h 0.00");
  // Alone, there is nothing for it to follow.
  const second = anchorAt(file, / x 5\.60 /u);
  edit(file, 1, / · x 5\.60 y 4\.70/u, (l) => l.replace("y 4.70", "y 5.90"));
  const alone = await ao("save", file);
  expect(alone.exit).toBe(1);
  expect(alone.text).toContain(`the box typed for ${second}: it goes where the pieces it joins go, so move those`);
  expect(readFileSync(slidePath(file, 1), "utf8")).toContain(" · x 5.60 y 4.70 w 1.40 h 0.00");
});

it("follows a member of a group, and a group that holds both boxes keeps it as it is inside", async () => {
  const file = await chartOpened([
    {
      kind: "group",
      name: "Chart",
      box: box(1, 2, 9.2, 1.6),
      child: box(0, 0, 4.6, 0.8),
      children: [
        { ...step("card the wool", 0, 0), box: box(0, 0, 1.6, 0.8) } as never,
        { ...step("wet the felt", 3, 0), box: box(3, 0, 1.6, 0.8) } as never,
        joined("card the wool", "wet the felt", [1.6, 0.4, 1.4, 0]),
      ],
    },
  ]);
  // The group draws its members at twice their size: the arrow from x 4.20 to x 7.00 at y 2.80.
  expect(await lineIn(file, / arrow from /u)).toContain(" · x 4.20 y 2.80 w 2.80 h 0.00");
  edit(file, 1, /wet the felt/u, (l) => l.replace("x 7.00 y 2.00 w 3.20", "x 8.00 y 2.00 w 2.20"));
  expect((await ao("save", file)).exit).toBe(0);
  expect(await lineIn(file, / arrow from /u)).toContain(" · x 4.20 y 2.80 w 3.80 h 0.00");
  edit(file, 1, /group "Chart"/u, (l) => l.replace("y 2.00", "y 4.00"));
  expect((await ao("save", file)).exit).toBe(0);
  expect(await lineIn(file, / arrow from /u)).toContain(" · x 4.20 y 4.80 w 3.80 h 0.00");
});
