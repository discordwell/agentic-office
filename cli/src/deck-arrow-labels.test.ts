// The words of an arrow stand by it where they can be read, over no box and no other arrow, as the slide's other
// arrows have them.
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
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

describe("their place", () => {
  interface Box {
    readonly x: number;
    readonly y: number;
    readonly r: number;
    readonly b: number;
  }

  /** The box of the words `words`, as the file read anew shows it. */
  async function boxOf(file: string, words: string): Promise<Box> {
    const line = await lineIn(file, new RegExp(`text box .*: ${words}$`, "u"));
    const [, x, y, w, h] = (/ x (\S+) y (\S+) w (\S+) h (\S+)/u.exec(line) ?? []).map(Number);
    expect(line).not.toBe("");
    return { x: x ?? 0, y: y ?? 0, r: (x ?? 0) + (w ?? 0), b: (y ?? 0) + (h ?? 0) };
  }

  /** How much of an inch two boxes share, across or down, whichever is less; none or less where they are apart. */
  const shared = (a: Box, b: Box): number => Math.min(Math.min(a.r, b.r) - Math.max(a.x, b.x), Math.min(a.b, b.b) - Math.max(a.y, b.y));

  /** What of a text box holds no words: its insets. */
  const BARE = 0.06;

  async function save(file: string, line: string): Promise<void> {
    pieceAdded(file, 1, line);
    const { exit, text } = await ao("save", file);
    expect(text).not.toContain("Not written");
    expect(exit).toBe(0);
  }

  it("keeps them off the run their own arrow turns into", async () => {
    // Out of the right of the first box and down into the second, so the start of its first run ends at the turn.
    const file = await chartOpened([step("card the wool", 1, 2), step("dry it flat", 2.2, 4)]);
    await save(file, `arrow from ${at(file, "card the wool")} right to ${at(file, "dry it flat")} top · elbow: if it is wet`);
    const words = await boxOf(file, "if it is wet");
    expect(words.x >= 3 - BARE || words.r <= 3 + BARE || words.b <= 2.4 + BARE).toBe(true);
    expect(shared(words, { x: 1, y: 2, r: 2.6, b: 2.8 })).toBeLessThanOrEqual(BARE);
    expect(await lineIn(file, /: if it is wet$/u)).toContain("beside {");
  });

  it("writes them past two boxes that touch, whose arrow has no length", async () => {
    const file = await chartOpened([step("card the wool", 1, 3), step("wet the felt", 2.6, 3)]);
    await save(file, `arrow from ${at(file, "card the wool")} right to ${at(file, "wet the felt")} left · straight: patio`);
    const words = await boxOf(file, "patio");
    expect((words.x + words.r) / 2).toBeCloseTo(2.6, 1);
    expect(words.b <= 3 + BARE || words.y >= 3.8 - BARE).toBe(true);
    expect(await lineIn(file, /: patio$/u)).toContain("beside {");
  });

  it("puts words typed on an arrow that stands beside it as it is drawn", async () => {
    const bend = { geom: "bentConnector3", adjusts: [20_000] };
    const file = await chartOpened([
      step("card the wool", 1, 2),
      step("dry it flat", 5, 4),
      joined("card the wool", "dry it flat", [2.6, 2.4, 2.4, 2], bend),
      beside("Yes", 7, 6),
    ]);
    const [was] = connectorsIn(file);
    edit(file, 1, / arrow from /u, (l) => `${l}: when dry`);
    const { exit, text } = await ao("save", file);
    expect(text).not.toContain("Not written");
    expect(exit).toBe(0);
    expect(connectorsIn(file)[0]).toBe(was);
    expect(await lineIn(file, /: when dry$/u)).toContain("beside {");
  });

  /** A small text box beside a connector on a fill of its own. */
  const onFill = (text: string, x: number, y: number, rgb: string): GPiece => ({
    kind: "shape",
    name: `Label ${text}`,
    textBox: true,
    box: box(x, y, 0.5, 0.3),
    fill: { rgb },
    body: { paras: [{ runs: [{ text, size: 11 }] }] },
  });

  /** The XML of the text box that holds `words`. */
  const xmlOf = (file: string, words: string): string =>
    (deckPart(file, "/ppt/slides/slide1.xml").match(/<p:sp>[^]*?<\/p:sp>/gu) ?? []).find((x) => x.includes(`<a:t>${words}`)) ?? "";

  it("stands them at the middle of a short arrow between two boxes, an elbow that runs straight too, with no fill", async () => {
    const file = await chartOpened([step("card the wool", 1, 2), step("wet the felt", 1, 3.08), step("roll the mat", 1, 4.16)]);
    const [a, b, c] = [at(file, "card the wool"), at(file, "wet the felt"), at(file, "roll the mat")];
    await save(file, `arrow from ${a} to ${b} · elbow: patio\narrow from ${b} to ${c}: yard`);
    for (const [words, mid] of [["patio", 2.94], ["yard", 4.02]] as const) {
      const now = await boxOf(file, words);
      expect((now.y + now.b) / 2).toBeCloseTo(mid, 1);
      expect(now.x).toBeGreaterThanOrEqual(1.8);
      expect(xmlOf(file, words)).toContain("<a:noFill/>");
    }
  });

  it("stands them on their arrow, on a fill, where the words of the slide's other arrows do", async () => {
    const file = await chartOpened([
      ...[step("card the wool", 1, 2), step("wet the felt", 4.4, 2), step("roll the mat", 7.8, 2)],
      joined("card the wool", "wet the felt", [2.6, 2.4, 1.8, 0]),
      onFill("Yes", 3.25, 2.25, "FFFFFF"),
    ]);
    await save(file, `arrow from ${at(file, "wet the felt")} to ${at(file, "roll the mat")}: No`);
    const words = await boxOf(file, "No");
    expect((words.y + words.b) / 2).toBeCloseTo(2.4, 1);
    expect((words.x + words.r) / 2).toBeCloseTo(6.9, 1);
    expect(xmlOf(file, "No")).toMatch(/<a:solidFill><a:srgbClr val="FFFFFF"\/><\/a:solidFill>/u);
  });

  it("keeps them on the slide where their arrow runs by its edge", async () => {
    const file = await chartOpened([step("card the wool", 0.5, 2), step("wet the felt", 0.5, 2.95), step("roll the mat", 0.5, 3.9)]);
    await save(file, `arrow from ${at(file, "roll the mat")} left to ${at(file, "card the wool")} left · elbow: if it is still wet`);
    const words = await boxOf(file, "if it is still wet");
    expect(words.x).toBeGreaterThanOrEqual(0);
    expect(words.b).toBeLessThanOrEqual(7.5);
  });
});

describe("their look", () => {
  /** A text box of one line in a look of its own. */
  const said = (text: string, x: number, y: number, look: { readonly bold?: true; readonly italic?: true }): GPiece => ({
    kind: "shape",
    name: text,
    textBox: true,
    box: box(x, y, 0.5, 0.3),
    body: { paras: [{ runs: [{ text, size: 12, ...look }] }] },
  });

  const filled = (x: GPiece): GPiece => (x.kind === "shape" ? { ...x, fill: { rgb: "E8EEF5" } } : x);

  const boxes = [step("card the wool", 1, 2), step("wet the felt", 4, 2), step("roll the mat", 7, 2)].map(filled);

  const first = joined("card the wool", "wet the felt", [2.6, 2.4, 1.4, 0]);

  it.each([
    ["italic", { italic: true }, "*No*"],
  ] as const)("writes them %s where the words by the slide's other arrow are", async (_, look, shown) => {
    const file = await chartOpened([...boxes, first, said("Yes", 2.65, 2.08, look)]);
    pieceAdded(file, 1, `arrow from ${at(file, "wet the felt")} to ${at(file, "roll the mat")}: No`);
    const { exit, text } = await ao("save", file);
    expect(text).not.toContain("Not written");
    expect(exit).toBe(0);
    expect(await lineIn(file, /: \**No\**$/u)).toContain(`: ${shown}`);
  });
});

describe("an arrow with words led elsewhere", () => {
  it.each([3.2])("joins the side its line names, the piece's top at %f in", async (top) => {
    const file = await chartOpened([
      step("Card the wool", 4, 2),
      step("Wet the felt", 9, 5),
      step("Trim the edge", 5.49, top),
      joined("Card the wool", "Wet the felt", [4.8, 2.8, 4.2, 2.6], { sites: [2, 1] }),
      beside("No", 4.85, 2.82),
    ]);
    const [from, to] = [anchorAt(file, /: Card the wool$/u), anchorAt(file, /: Trim the edge$/u)];
    edit(file, 1, /\} arrow from /u, (l) => l.replace(/arrow from .*? · x [^·]*/u, `arrow from ${from} bottom to ${to} left `));
    const { exit, text } = await ao("save", file);
    expect(text).not.toMatch(/not written/iu);
    expect(exit).toBe(0);
    expect(await lineIn(file, /arrow from /u)).toMatch(/^arrow from \{\w+\} bottom to \{\w+\} left /u);
  });
});
