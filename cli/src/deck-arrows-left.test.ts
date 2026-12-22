// A save says once what a person would see wrong with a slide's arrows, one that ends in nothing or runs through a
// box, with the line that mends it.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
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
import { deckPart } from "./testing/small-deck.ts";

afterEach(removeCopies);

const at = (file: string, words: string): string => anchorAt(file, new RegExp(`: ${words}$`, "u"));

describe("ends, crossings and slants", () => {
  const NEW = "Faults new since ao open that the file still has";

  const NONE = "No fault new since ao open is left in the file.";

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
});

describe("a joined shape taken out", () => {
  const cardOf = (children: readonly GPiece[]): GPiece => ({ kind: "group", name: "Card", box: box(4, 2, 1.6, 2), children });

  /** The slide's file without the line of `anchor` and those indented under it. */
  function without(file: string, anchor: string): void {
    const path = slidePath(file, 1);
    const lines = readFileSync(path, "utf8").split("\n");
    const from = lines.findIndex((l) => l.startsWith(`${anchor} `));
    const to = lines.findIndex((l, i) => i > from && !l.startsWith(" "));
    writeFileSync(path, [...lines.slice(0, from), ...lines.slice(to)].join("\n"));
  }

  const deletion = (text: string, anchor: string): string => text.split("\n").find((l) => l.includes(`${anchor} `) && l.includes(" deleted")) ?? "";

  const glueIn = (xml: string | undefined): string[] => xml?.match(/<a:(?:st|end)Cxn [^>]*>/gu) ?? [];

  const placeIn = (xml: string | undefined): string | undefined => /<a:xfrm[^]*?<\/a:xfrm>/u.exec(xml ?? "")?.[0];

  it("says on a deleted box's line which arrows end free, and leaves them where they are drawn", async () => {
    const file = await chartOpened([
      ...[step("card the wool", 1, 2), step("wet the felt", 4, 2), step("roll the mat", 7, 2)],
      joined("card the wool", "wet the felt", [2.6, 2.4, 1.4, 0]),
      joined("wet the felt", "roll the mat", [5.6, 2.4, 1.4, 0]),
    ]);
    const wet = at(file, "wet the felt");
    const [into, out] = [anchorAt(file, / arrow from \{\w+\} right to \{\w+\} left · x 2\.60/u), anchorAt(file, / arrow .* x 5\.60/u)];
    const was = connectorsIn(file).map(placeIn);
    without(file, wet);
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(0);
    expect(deletion(text, wet)).toMatch(new RegExp(`deleted; arrows ${into} and ${out}, which it joined, end free there$`.replace(/[{}]/gu, "\\$&"), "u"));
    expect(connectorsIn(file).map(placeIn)).toEqual(was);
    expect(connectorsIn(file).map((x) => glueIn(x).length)).toEqual([1, 1]);
  });

  it("lets go of an arrow glued to a group by the group's own number", async () => {
    const file = await chartOpened([
      step("card the wool", 1, 2),
      cardOf([step("wet the felt", 4, 2), step("dry it flat", 4, 3.2)]),
      joined("Card", "card the wool", [2.6, 2.4, 1.4, 0], { sites: [1, 3], flipH: true }),
    ]);
    const group = anchorAt(file, /^\{\w+\} group /u);
    const arrow = anchorAt(file, / arrow /u);
    const [was] = connectorsIn(file);
    expect(glueIn(was)).toHaveLength(2);
    without(file, group);
    const { exit, text } = await ao("save", file);
    expect(exit).toBe(0);
    expect(deletion(text, group)).toMatch(new RegExp(`deleted; arrow ${arrow}, which it joined, ends free there$`.replace(/[{}]/gu, "\\$&"), "u"));
    const [now] = connectorsIn(file);
    expect(glueIn(now)).toHaveLength(1);
    expect(now).not.toContain("<a:stCxn");
    expect(placeIn(now)).toBe(placeIn(was));
  });
});

describe("on a copied slide", () => {
  const EMU = 914_400;

  /** A text box 0.6 in high whose words take two lines at 20 pt, and one at a size the save names. */
  const LONG = `<p:sp><p:nvSpPr><p:cNvPr id="91" name="Note 91"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${EMU}" y="${4 * EMU}"/><a:ext cx="${2 * EMU}" cy="${Math.round(0.6 * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2000"/><a:t>Lift the trays in May</a:t></a:r></a:p></p:txBody></p:sp>`;

  it("writes the line a copy adds on a slide of joined boxes", async () => {
    const made = written("new Trays.pptx", new Uint8Array());
    rmSync(made);
    await ao("new", made);
    writeFileSync(
      join(`${made}.ao`, "slides", "01a.md"),
      ['# slide · layout "Title Only"', "title: Trays", "pieces · row · x 0.60 y 1.85 w 12.00 h 1.40", "  - heading: Sow", "  - heading: Lift", ""].join("\n"),
    );
    expect((await ao("save", made)).exit).toBe(0);
    pieceAdded(made, 2, 'arrow from "Sow" to "Lift"');
    expect((await ao("save", made, "--close")).exit).toBe(0);
    const bytes = partsRewritten(
      new Uint8Array(readFileSync(made)),
      (d) => (d.slides[1] === undefined ? [] : [d.slides[1].part]),
      (xml) => xml.replace("</p:spTree>", `${LONG}</p:spTree>`),
    );
    const file = written("Trays.pptx", bytes);
    await ao("open", file);
    const own = readFileSync(slidePath(file, 2), "utf8");
    expect(own).toMatch(/^ *\{\w+\} arrow from \{\w+\} \w+ to \{\w+\} \w+ · /mu);
    writeFileSync(join(`${file}.ao`, "slides", "02b.md"), `${own.trimEnd()}\ntext box · x 6.00 y 5.00 w 5.00 h 0.50: Label each tray\n`);
    const s = await ao("save", file);
    expect(s.text).not.toMatch(/did not copy one for one/u);
    expect(s.exit, s.text).toBe(0);
    const words = [...deckPart(file, "/ppt/slides/slide3.xml").matchAll(/<a:t>([^<]*)</gu)].map((m) => m[1]);
    expect(words).toEqual(expect.arrayContaining(["Trays", "Sow", "Lift", "Lift the trays in May", "Label each tray"]));
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});
