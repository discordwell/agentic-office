// What a save says of a slide's arrows as a person sees them: those that end in nothing once a box between two others is
// deleted, with the line that joins the two; one that runs through a box, with the way round it; one that slants by a
// hair, with the box's place; one that slants where the others turn; and words that no longer stand beside theirs. What
// the file had at ao open is not named, and the line a fault names clears it.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { anchorAt, beside, chartOpened, connectorsIn, joined, lineIn, step } from "./testing/flow-chart.ts";

afterEach(removeCopies);

const NEW = "Faults new since ao open that the file still has";
const NONE = "No fault new since ao open is left in the file.";
const at = (file: string, words: string): string => anchorAt(file, new RegExp(`: ${words}$`, "u"));
const arrowAt = (file: string, ends: string): string => anchorAt(file, new RegExp(`^\\{\\w+\\} arrow ${ends.replace(/[{}]/gu, "\\$&")}`, "u"));
/** The slide's file without the lines that start with these anchors. */
const without = (file: string, ...anchors: readonly string[]): void => {
  const path = slidePath(file, 1);
  const lines = readFileSync(path, "utf8").split("\n");
  writeFileSync(path, lines.filter((l) => !anchors.some((a) => l.startsWith(`${a} `))).join("\n"));
};
const ownLine = (file: string, anchor: string, line: string): void =>
  edit(file, 1, new RegExp(`^${anchor.replace(/[{}]/gu, "\\$&")} `, "u"), () => line);
const faultsOf = (text: string): string[] => {
  const lines = text.split("\n");
  const from = lines.findIndex((l) => l.startsWith(NEW));
  return from < 0 ? [] : lines.slice(from + 1).filter((l) => l.startsWith("- "));
};

/** Four boxes in a row and an arrow between each two. */
const row = (): Promise<string> =>
  chartOpened([
    step("card the wool", 0.6, 2),
    step("lay the batt", 3, 2),
    step("wet the felt", 5.4, 2),
    step("roll the mat", 7.8, 2),
    joined("card the wool", "lay the batt", [2.2, 2.4, 0.8, 0]),
    joined("lay the batt", "wet the felt", [4.6, 2.4, 0.8, 0]),
    joined("wet the felt", "roll the mat", [7, 2.4, 0.8, 0]),
    beside("damp", 4.75, 2.1),
  ]);

it("names the arrows a deleted box leaves ending in nothing, once, with the line that joins its two neighbours", async () => {
  const file = await row();
  const [lay, wet, roll] = [at(file, "lay the batt"), at(file, "wet the felt"), at(file, "roll the mat")];
  const [into, out] = [arrowAt(file, `from ${lay}`), arrowAt(file, `from ${wet}`)];
  without(file, wet);
  const { exit, text } = await ao("save", file);
  expect(exit).toBe(0);
  expect(text).not.toContain("Not written");
  const write = `${into} arrow from ${lay} to ${roll}`;
  expect(faultsOf(text)).toEqual([
    expect.stringMatching(new RegExp(`: ${into} and ${out} end in nothing, as the piece joined there is gone: write \`${write}\`, and delete the line of ${out}$`.replace(/[{}]/gu, "\\$&"), "u")),
  ]);
  expect(connectorsIn(file)).toHaveLength(3);
  ownLine(file, into, write);
  without(file, out);
  const after = await ao("save", file);
  expect(after.text).toContain(NONE);
  expect(await lineIn(file, new RegExp(`to ${roll}`.replace(/[{}]/gu, "\\$&"), "u"))).toMatch(/^arrow from \{\w+\} right to \{\w+\} left · x 4\.60 y 2\.40 w 3\.20 h 0\.00/u);
});

it("leads the arrows to a new box put where the deleted one stood", async () => {
  const file = await row();
  const [lay, wet, roll] = [at(file, "lay the batt"), at(file, "wet the felt"), at(file, "roll the mat")];
  const [into, out] = [arrowAt(file, `from ${lay}`), arrowAt(file, `from ${wet}`)];
  ownLine(file, wet, "rounded rectangle · x 5.40 y 2.00 w 1.60 h 0.80: soap the felt");
  const { text } = await ao("save", file);
  const soap = at(file, "soap the felt");
  expect(faultsOf(text)).toEqual([
    expect.stringContaining(`write \`${into} arrow from ${lay} to ${soap}\` and \`${out} arrow from ${soap} to ${roll}\``),
  ]);
});

it("says nothing of arrows deleted with their box, and names words left where one stood", async () => {
  const file = await row();
  const [wet, damp] = [at(file, "wet the felt"), at(file, "damp")];
  const into = arrowAt(file, `from ${at(file, "lay the batt")}`);
  expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(new RegExp(`^${damp} text box · .* · beside ${into}(?: · |: )`.replace(/[{}]/gu, "\\$&"), "mu"));
  without(file, wet, into, arrowAt(file, `from ${wet}`));
  const { text } = await ao("save", file);
  expect(faultsOf(text)).toEqual([expect.stringMatching(/ text box: it stood beside \{\w+\}, which is gone: delete its line, or put it beside another arrow$/u)]);
});

it("names an arrow that runs through boxes once, with the way round, which clears it", async () => {
  const file = await row();
  const [card, lay, wet, roll] = ["card the wool", "lay the batt", "wet the felt", "roll the mat"].map((t) => at(file, t));
  pieceAdded(file, 1, `arrow from ${card} right to ${roll} left`);
  const { text } = await ao("save", file);
  const said = faultsOf(text);
  expect(said).toHaveLength(1);
  const [, over, line] = /: it runs through (.+): write its line as `(\{\w+\} arrow from \{\w+\} (?:top|bottom) to \{\w+\} (?:top|bottom) · elbow)`, which goes round$/u.exec(said[0] ?? "") ?? [];
  expect(over).toBe(`${lay} and ${wet}`);
  expect((await ao("close", file)).text).toMatch(
    /^- slide 1, arrow from "card the wool" right to "roll the mat" left: it runs through "lay the batt" and "wet the felt"\. In slides\/01-\w+\.md line \d+ write its line as `/mu,
  );
  ownLine(file, line?.slice(0, line.indexOf(" ")) ?? "", line ?? "");
  expect((await ao("save", file)).text).toContain(NONE);
  expect(await lineIn(file, / elbow/u)).not.toContain("runs through");
});

it("names a box that stands a hair out of line with its neighbours once, and its place", async () => {
  const file = await row();
  const wet = at(file, "wet the felt");
  edit(file, 1, /: wet the felt$/u, (l) => l.replace("y 2.00", "y 2.05"));
  const { text } = await ao("save", file);
  const said = new RegExp(`: it slants by 0.05 in, as ${wet} stands that much lower than {\\w+}: write \`y 2.00\` for \`y 2.05\` on ${wet}'s line$`.replace(/[{}.]/gu, "\\$&"), "u");
  expect(faultsOf(text)).toEqual([expect.stringMatching(said)]);
  edit(file, 1, /: wet the felt$/u, (l) => l.replace("y 2.05", "y 2.00"));
  expect((await ao("save", file)).text).toContain(NONE);
});

it("names an arrow that slants where the slide's others go across, and one word turns it", async () => {
  const file = await chartOpened([
    ...["card the wool", "lay the batt", "wet the felt", "roll the mat", "dry it flat"].map((t, i) => step(t, 0.6 + 2.4 * i, 2)),
    ...["card the wool", "lay the batt", "wet the felt", "roll the mat"].map((t, i, all) => joined(t, all[i + 1] ?? "dry it flat", [2.2 + 2.4 * i, 2.4, 0.8, 0])),
  ]);
  edit(file, 1, /: dry it flat$/u, (l) => l.replace("y 2.00", "y 4.00"));
  const { text } = await ao("save", file);
  expect(faultsOf(text)).toEqual([expect.stringContaining("it slants, where the slide's others go across, down or turn: add ` · elbow` to its line")]);
  edit(file, 1, / h 2\.00/u, (l) => `${l} · elbow`);
  expect((await ao("save", file)).text).toContain(NONE);
});

it("names words that a save moves off their arrow, with the place that puts them back, and none that stood so at open", async () => {
  const file = await row();
  edit(file, 1, /: damp$/u, (l) => l.replace("y 2.10", "y 5.00"));
  const { text } = await ao("save", file);
  const [said = ""] = faultsOf(text);
  const back = /it stood beside \{\w+\} and stands off it: write `x (\S+) y (\S+)` on its line$/u.exec(said);
  expect(back?.slice(1)).toEqual(["4.75", "2.10"]);
  edit(file, 1, /: damp$/u, (l) => l.replace("y 5.00", `y ${back?.[2] ?? ""}`));
  expect((await ao("save", file)).text).toContain(NONE);
});

it("puts words back over the two boxes where there is no room between them, and names none that stand there", async () => {
  const file = await chartOpened([
    step("is it dry", 3, 3, "diamond"),
    step("roll the mat", 4.7, 3),
    joined("is it dry", "roll the mat", [4.6, 3.4, 0.1, 0]),
    beside("yes", 4.4, 3.1),
  ]);
  const put = (y: string): void => edit(file, 1, /: yes$/u, (l) => l.replace(/ y \S+/u, ` y ${y}`));
  put("5.00");
  const { text } = await ao("save", file);
  expect(faultsOf(text)).toEqual([expect.stringMatching(/ and stands off it: write `x 4\.40 y 2\.70` on its line$/u)]);
  put("2.70");
  expect((await ao("save", file)).text).toContain(NONE);
  put("2.62");
  expect((await ao("save", file)).text).toContain(NONE);
});

it("names nothing the file had when it was opened", async () => {
  const file = await chartOpened([
    step("card the wool", 0.6, 2),
    step("wet the felt", 5.4, 2.05),
    step("roll the mat", 7.8, 2.05),
    joined("card the wool", "roll the mat", [2.2, 2.4, 5.6, 0.05]),
    step("dry it flat", 3, 4.4),
  ]);
  expect(await lineIn(file, / arrow from /u)).toMatch(/ · runs through \{\w+\}, which an elbow from \{\w+\} (?:top|bottom) to \{\w+\} (?:top|bottom) goes round/u);
  edit(file, 1, /: dry it flat$/u, (l) => l.replace("dry it flat", "dry it slowly"));
  expect((await ao("save", file)).text).toContain(NONE);
});
