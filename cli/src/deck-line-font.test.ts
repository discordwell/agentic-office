// A typeface typed on a line, as the folder shows one on another line, is the typeface of that piece's words: on a new
// text box, on a new slide's title, on a piece that stands. The theme's own is written as the theme's, whose line then
// states none; what a face is drawn with here, copied along with it, asks nothing.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { boxOf, contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** Two slides, a text box of the first in Georgia; the theme's fonts are Calibri Light and Calibri. */
const deck = (): Uint8Array =>
  smallDeck("Loom notes", [
    { layout: "Title Only", pieces: [titleOf("Warp and weft"), boxOf("Note 2", 2, "Thread it at noon", { size: 18, font: "Georgia" })] },
    { layout: "Title and Content", pieces: [titleOf("Shuttles"), contentOf(["Two of ash"])] },
    { layout: "Title Only", pieces: [titleOf("Dyes"), boxOf("Note 2", 2, "Madder first", { size: 18 })] },
  ]);

/** The typefaces the runs of the piece with `words` name on slide n of the saved file. */
function facesOf(file: string, n: number, words: string): (string | undefined)[] {
  const runs = (savedDeck(file).deck.slides[n - 1]?.pieces ?? []).flatMap((p) => p.text?.paragraphs ?? []).filter((x) => x.runs.some((r) => r.kind === "text" && r.text.includes(words))).flatMap((x) => x.runs);
  return runs.map((r) => (r.kind === "math" || r.props.font === undefined ? undefined : JSON.stringify(r.props.font)));
}
const lineOf = (text: string, words: string): string => text.split("\n").find((l) => l.includes(words)) ?? "";

describe("a typeface typed on a line", () => {
  let file = "";
  beforeEach(async () => {
    file = written("Loom.pptx", deck());
    expect((await ao("open", file)).exit).toBe(0);
  });

  it("is a new text box's, copied from the line that shows it", async () => {
    const shown = lineOf(readFileSync(slidePath(file, 1), "utf8"), "Thread it at noon");
    expect(shown).toMatch(/ · font Georgia/u);
    const path = slidePath(file, 3);
    writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${shown.replace(/^\{\w+\} /u, "").replace(/ y \d+\.\d+ /u, " y 4.00 ").replace("Thread it at noon", "Then the indigo")}\n`);
    const saved = await ao("save", file);
    expect(saved.text).not.toContain("not written");
    expect(saved.exit).toBe(0);
    expect(facesOf(file, 3, "indigo")).toEqual([expect.stringContaining("Georgia")]);
    expect(lineOf(await reread(file, 3), "indigo")).toMatch(/ · font Georgia/u);
  });

  it("is a new slide's title's and text's", async () => {
    writeFileSync(
      join(`${file}.ao`, "slides", "02a.md"),
      '# slide · layout "Title and Content"\ntitle · font Georgia: Bobbins\ncontent · font Georgia:\n  Wind them tight\n  Keep them dry\n',
    );
    const saved = await ao("save", file);
    expect(saved.text).not.toContain("not written");
    expect(saved.exit).toBe(0);
    for (const words of ["Bobbins", "Wind them", "Keep them"]) expect(facesOf(file, 3, words)).toEqual([expect.stringContaining("Georgia")]);
  });

  it("is a standing piece's, in place of the one it had, and said to be drawn with another here", async () => {
    edit(file, 1, /Thread it at noon/u, (l) => l.replace(/ · font Georgia(?: \([^)]*\))?/u, " · font Palatino Linotype"));
    const saved = await ao("save", file);
    expect(saved.exit).toBe(0);
    expect(saved.text).toMatch(/its font set to Palatino Linotype|font set to Palatino Linotype/u);
    expect(facesOf(file, 1, "Thread")).toEqual([expect.stringContaining("Palatino Linotype")]);
  });

  it("is the theme's where the theme has it, and the line then states none", async () => {
    edit(file, 1, /Thread it at noon/u, (l) => l.replace(/ · font Georgia(?: \([^)]*\))?/u, " · font Calibri"));
    const saved = await ao("save", file);
    expect(saved.text).not.toContain("not written");
    expect(saved.text).toMatch(/font set to Calibri, the theme's, so its line states none/u);
    expect(saved.exit).toBe(0);
    expect(facesOf(file, 1, "Thread")).toEqual([expect.stringContaining('"theme":"minor"')]);
    expect(lineOf(await reread(file, 1), "Thread")).not.toContain("font ");
  });

  it("is asked for where a line names two", async () => {
    edit(file, 3, /Madder first/u, (l) => l.replace(": Madder", " · fonts Georgia, Courier New: Madder"));
    const saved = await ao("save", file);
    expect(saved.text).toMatch(/names two typefaces: write the one its words should have, as `font Georgia`/u);
    expect(facesOf(file, 3, "Madder")).toEqual([undefined]);
  });
});
