// Lines put in beside a floating text box: under one on a paragraph of its own, as a cover's, and between a
// paragraph's words and the line of the box it holds. The first was refused as an object a save cannot change, the
// second as out of place, and a paragraph cut in two there lost its second half.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { boxRun } from "./testing/text-boxes.ts";
import { decided, par, run, wordsOf } from "./testing/word-links.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BOX = boxRun(par(run("Doors open at six")));
const BOX_LINE = '⟦text box: "Doors open at six"⟧';
/** A cover: a line, a box on a paragraph of its own, a line. */
const COVER = [par(run("Lantern fair")), par(BOX), par(run("Bring a warm coat."))];
/** A notice whose second paragraph holds the box beside its words. */
const NOTICE = [
  par(run("Lantern fair")),
  par(run("Stalls stand along the quay"), BOX, run(" until the tide turns.")),
  par(run("Bring a warm coat.")),
];
const STALLS = "Stalls stand along the quay until the tide turns.";

const plain = (lines: readonly string[]): string[] =>
  lines.filter((l) => l !== "" && !l.startsWith("  ↳")).map((l) => l.replace(/^\{\w+\} /u, ""));
/** The text of each paragraph of the body, a box's own words aside. */
const paragraphs = (xml: string): string[] =>
  xml
    .replace(/<mc:AlternateContent[\s\S]*?<\/mc:AlternateContent>/gu, "")
    .split("</w:p>")
    .slice(0, -1)
    .map(wordsOf);

describe.each(SAVES)("saved $how", ({ flags, how }) => {
  /** Rejecting a tracked save's changes leaves the file as it was. */
  const rejected = (file: string, was: readonly string[]): void => {
    if (how === "tracked") expect(paragraphs(decided(file, "reject"))).toEqual(was);
  };

  /** The file of these paragraphs saved with `put` under the line that holds `under`; the lines it opens with. */
  async function saved(
    blocks: readonly string[],
    under: string,
    put: readonly string[],
  ): Promise<{ readonly file: string; readonly lines: string[] }> {
    const file = wordFile("Lantern fair.docx", blocks.join(""));
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.flatMap((l) => (l.includes(under) ? [l, ...put] : [l])));
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    return { file, lines: plain(await reopenedLines(file)) };
  }

  it.each<[string, string[], string[]]>([
    ["a line", ["Boats leave at dusk."], ["Boats leave at dusk."]],
    ["two lines", ["Boats leave at dusk.", "Fares at the gate."], ["Boats leave at dusk.", "Fares at the gate."]],
    ["a heading", ["# Boats"], ["# Boats"]],
  ])("%s under a box on a paragraph of its own", async (_, put, shown) => {
    const { file, lines } = await saved(COVER, "text box", put);
    expect(lines.slice(0, 2 + shown.length)).toEqual(["Lantern fair", BOX_LINE, ...shown]);
    rejected(file, ["Lantern fair", "", "Bring a warm coat."]);
  });

  it("items under a box on a paragraph of its own", async () => {
    const { lines } = await saved(COVER, "text box", ["- Rope", "- Oars"]);
    expect(lines.slice(1, 4)).toEqual([BOX_LINE, "- ⟨•⟩ Rope", "- ⟨•⟩ Oars"]);
  });

  it("a table under a box on a paragraph of its own", async () => {
    const { lines } = await saved(COVER, "text box", ["", "⟦table⟧", "| Boat | Fare |", "| Gannet | 4 |"]);
    expect(lines[1]).toBe(BOX_LINE);
    expect(lines[2]).toContain("⟦table");
    expect(lines[3]).toMatch(/\*\*Boat\*\* .*\*\*Fare\*\*/u);
    expect(lines[4]).toMatch(/Gannet .*4/u);
    expect(lines).toContain("Bring a warm coat.");
  });

  it("a line under a box that ends the body, and one between two boxes", async () => {
    const last = await saved(COVER.slice(0, 2), "text box", ["Boats leave at dusk."]);
    expect(last.lines.slice(0, 3)).toEqual(["Lantern fair", BOX_LINE, "Boats leave at dusk."]);
    const other = par(boxRun(par(run("Doors close at ten")), 22));
    const two = await saved([par(BOX), other], "open at six", ["Boats leave at dusk."]);
    expect(two.lines.slice(0, 3)).toEqual([
      BOX_LINE,
      "Boats leave at dusk.",
      '⟦text box: "Doors close at ten"⟧',
    ]);
  });

  it("a line above a box that starts the body", async () => {
    const file = wordFile("Lantern fair.docx", COVER.slice(1).join(""));
    await runAo(["open", file], {});
    editBody(file, (lines) => ["Boats leave at dusk.", ...lines]);
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    const lines = plain(await reopenedLines(file));
    expect(lines.slice(0, 3)).toEqual(["Boats leave at dusk.", BOX_LINE, "Bring a warm coat."]);
  });

  it.each<[string, string[]]>([
    ["a line", ["Boats leave at dusk."]],
    ["two lines", ["Boats leave at dusk.", "Fares at the gate."]],
  ])("%s between a paragraph's words and its box go after the paragraph", async (_, put) => {
    const { file, lines } = await saved(NOTICE, "Stalls stand", put);
    expect(lines.slice(0, 4 + put.length)).toEqual([
      "Lantern fair",
      STALLS,
      BOX_LINE,
      ...put,
      "Bring a warm coat.",
    ]);
    expect(paragraphs(decided(file, "accept"))).toEqual(["Lantern fair", STALLS, ...put, "Bring a warm coat."]);
    rejected(file, ["Lantern fair", STALLS, "Bring a warm coat."]);
  });

  it("a paragraph cut in two above its box's line keeps both halves", async () => {
    const file = wordFile("Lantern fair.docx", NOTICE.join(""));
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.flatMap((l) => {
        const [head, tail] = l.split(" until ");
        return tail === undefined ? [l] : [`${head ?? ""}.`, `Until ${tail}`];
      }),
    );
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    const halves = ["Stalls stand along the quay.", "Until the tide turns."];
    expect(paragraphs(decided(file, "accept"))).toEqual(["Lantern fair", ...halves, "Bring a warm coat."]);
    const lines = plain(await reopenedLines(file));
    expect(lines.slice(1, 4)).toEqual([halves[0], BOX_LINE, halves[1]]);
    rejected(file, ["Lantern fair", STALLS, "Bring a warm coat."]);
  });
});
