// A flow chart in a group is changed as one on the slide is: a box moved out of the group's own box takes its arrows
// along and the group grows to hold it, as PowerPoint's does, with every other piece where it was, also in a group in a
// group, turned or drawn at another scale; the line that makes room moves its members, and a new arrow goes in it.
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { chartOpened, connectorsIn, joined, lineIn, step } from "./testing/flow-chart.ts";

afterEach(removeCopies);

type Group = Extract<GPiece, { kind: "group" }>;
const group = (name: string, at: readonly [number, number, number, number], children: readonly GPiece[], more: Partial<Group> = {}): GPiece => ({
  kind: "group",
  name,
  box: box(...at),
  children,
  ...more,
});
/** Four boxes, two by two, and the arrows round them. */
const CHART: readonly GPiece[] = [
  step("card the wool", 1, 2),
  step("lay the batt", 4, 2),
  step("wet the felt", 4, 4),
  step("roll the mat", 1, 4),
  joined("card the wool", "lay the batt", [2.6, 2.4, 1.4, 0]),
  joined("lay the batt", "wet the felt", [4.8, 2.8, 0, 1.2], { sites: [2, 0] }),
];
const AT = [1, 2, 4.6, 2.8] as const;

const boxesOf = async (file: string): Promise<Record<string, string>> =>
  Object.fromEntries(
    [...(await reread(file, 1)).matchAll(/^ *\{\w+\} (?:(group "[^"]+").*?|.*?) · (x \S+ y \S+ w \S+ h \S+)(?:[^:\n]*: (.*)|[^:\n]*)$/gmu)].flatMap((m) => {
      const name = m[1] ?? m[3];
      return name === undefined ? [] : [[name, m[2] ?? ""]];
    }),
  );

it("grows a group round the box moved out of it, whose arrow follows, and moves nothing else", async () => {
  const file = await chartOpened([group("Chart", AT, CHART)]);
  const was = await boxesOf(file);
  edit(file, 1, /: wet the felt$/u, (l) => l.replace("x 4.00 y 4.00", "x 6.50 y 5.20"));
  const { exit, text } = await ao("save", file);
  expect(text).not.toContain("Not written");
  expect(text).toContain("1 arrow follows the pieces it joins");
  expect(exit).toBe(0);
  expect(await boxesOf(file)).toEqual({
    ...was,
    'group "Chart"': "x 1.00 y 2.00 w 7.10 h 4.00",
    "wet the felt": "x 6.50 y 5.20 w 1.60 h 0.80",
  });
  expect(await lineIn(file, / bottom to /u)).toContain("x 4.80 y 2.80 w 2.50 h 2.40");
});

it.each([
  ["at half the scale", { child: box(2, 4, 9.2, 5.6) }],
  ["turned a quarter", { rot: 90 }],
  ["flipped", { flipH: true }],
] as const)("grows a group %s, in one that grows with it", async (_, more) => {
  const file = await chartOpened([group("Outer", AT, [group("Chart", AT, CHART, more)])]);
  const was = await boxesOf(file);
  const right = (b: string | undefined): number => {
    const [, x, w] = /^x (\S+) y \S+ w (\S+) /u.exec(b ?? "") ?? [];
    return Number(x) + Number(w);
  };
  edit(file, 1, /: wet the felt$/u, (l) => l.replace(/ x (\S+)/u, (_all, x: string) => ` x ${(Number(x) + 5).toFixed(2)}`));
  expect((await ao("save", file)).exit).toBe(0);
  const now = await boxesOf(file);
  const still = ["card the wool", "lay the batt", "roll the mat"];
  expect(still.map((t) => now[t])).toEqual(still.map((t) => was[t]));
  expect(right(now["wet the felt"])).toBeCloseTo(right(was["wet the felt"]) + 5, 2);
  for (const g of ['group "Chart"', 'group "Outer"']) expect(right(now[g])).toBeCloseTo(right(now["wet the felt"]), 1);
});

it("makes room among a group's members, and draws a new arrow in the group", async () => {
  const file = await chartOpened([group("Chart", AT, CHART), step("sell the felt", 7, 4)]);
  const lines = (await reread(file, 1)).split("\n");
  const [wet = "", roll = ""] = ["wet the felt", "roll the mat"].map((t) => /\{\w+\}/u.exec(lines.find((l) => l.endsWith(`: ${t}`)) ?? "")?.[0]);
  pieceAdded(file, 1, `everything below y 3.50 moves down 1.00\narrow from ${wet} to ${roll}`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toContain("Not written");
  expect(exit).toBe(0);
  const now = await boxesOf(file);
  expect(now["lay the batt"]).toBe("x 4.00 y 2.00 w 1.60 h 0.80");
  expect(["wet the felt", "roll the mat", "sell the felt"].map((t) => now[t])).toEqual([
    "x 4.00 y 5.00 w 1.60 h 0.80",
    "x 1.00 y 5.00 w 1.60 h 0.80",
    "x 7.00 y 5.00 w 1.60 h 0.80",
  ]);
  expect(now['group "Chart"']).toBe("x 1.00 y 2.00 w 4.60 h 3.80");
  expect(connectorsIn(file)).toHaveLength(3);
  expect(await reread(file, 1)).toMatch(new RegExp(`^ {2}\\{\\w+\\} arrow from \\${wet.replace("}", "\\}")} left to \\${roll.replace("}", "\\}")} right · x 2\\.60 y 5\\.40 w 1\\.40 h 0\\.00`, "mu"));
});
