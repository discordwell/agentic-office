// Where a click on a shape or a picture leads, `link https://…` on its line in the deck's folder: shown, given, led
// elsewhere and taken off there, and given to a new piece on the line that adds it.
import { writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { framedSquarePng } from "./testing/png.ts";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { linkDeck, slideLinks } from "./testing/link-deck.ts";

afterEach(removeCopies);

const SITE = "https://pebblewharf.example";
/** The links of slide 1's pieces, by the piece's name. */
const pieces = (file: string): [string, string][] =>
  slideLinks(file, 1).filter(([w]) => /^(?:Rounded|Picture|TextBox)/u.test(w));

async function opened(): Promise<string> {
  const file = linkDeck("Open days.pptx");
  await ao("open", file);
  return file;
}

describe("a link on a shape or a picture", () => {
  it("shows on its line, and leads to the address the line now gives, no other piece's with it", async () => {
    const file = await opened();
    expect(await reread(file, 1)).toMatch(
      /picture "Picture 6" [^\n]* · link https:\/\/pebblewharf\.example\/crew\n/u,
    );
    edit(file, 1, /: Ask the crew$/u, (l) => l.replace(`${SITE}/crew`, `${SITE}/team`));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toContain(`link: ${SITE}/crew → ${SITE}/team`);
    expect(pieces(file)).toEqual([
      ["Rounded Rectangle 4", `${SITE}/team`],
      ["Picture 6", `${SITE}/crew`],
    ]);
  });

  it("is given to a shape beside a link of its words, and to a picture that leads to a slide", async () => {
    const file = await opened();
    edit(file, 1, /: Book a boat$/u, (l) =>
      l.replace(": Book a boat", ` · link ${SITE}/boats: Book [a boat](${SITE}/one)`),
    );
    edit(file, 1, /picture "Picture 5"/u, (l) => `${l} · link slide2.xml`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(slideLinks(file, 1)).toEqual(
      expect.arrayContaining([
        ["a boat", `${SITE}/one`],
        ["Rounded Rectangle 3", `${SITE}/boats`],
        ["Picture 5", "slide2.xml"],
      ]),
    );
  });

  it("leads a picture and a new shape to a slide by its place", async () => {
    const file = await opened();
    edit(file, 1, /picture "Picture 5"/u, (l) => `${l} · link slide 2`);
    pieceAdded(file, 1, "rounded rectangle · x 5.00 y 6.60 w 2.50 h 0.60 · link #2: To the plan");
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(slideLinks(file, 1)).toEqual(expect.arrayContaining([["Picture 5", "slide2.xml"]]));
    expect(await reread(file, 1)).toMatch(/· link slide2\.xml[^\n]*: To the plan\n/u);
  });

  it("is taken off with the words that say it, and the piece stays", async () => {
    const file = await opened();
    edit(file, 1, /: Ask the crew$/u, (l) => l.replace(` · link ${SITE}/crew`, ""));
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toContain(`link to ${SITE}/crew taken off`);
    expect(pieces(file)).toEqual([["Picture 6", `${SITE}/crew`]]);
    expect(await reread(file, 1)).toMatch(/: Ask the crew\n/u);
  });

  it("is read before its box, with a colon, and on a line of its own under a picture", async () => {
    const file = await opened();
    edit(file, 1, /picture "Picture 5"/u, (l) => l.replace(" · x", ` · link ${SITE}/quay · x`));
    edit(file, 1, /: Book a boat$/u, (l) => l.replace(": Book", ` · link: ${SITE}/boats: Book`));
    edit(file, 1, /alt: A crane/u, (l) => `  link: ${SITE}/crane\n${l}`);
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(pieces(file)).toEqual([
      ["Rounded Rectangle 3", `${SITE}/boats`],
      ["Rounded Rectangle 4", `${SITE}/crew`],
      ["Picture 5", `${SITE}/quay`],
      ["Picture 6", `${SITE}/crane`],
    ]);
  });

  it("is given to a new picture and a new text box, and a new shape has its line's and not the copied one's", async () => {
    const file = await opened();
    writeFileSync(join(dirname(file), "quay.png"), framedSquarePng(40, 10, 29));
    pieceAdded(
      file,
      1,
      [
        `text box · x 5.00 y 6.90 w 4.00 h 0.40 · link ${SITE}/map: See the map`,
        `picture · x 11.00 y 5.00 w 1.00 h 0.80 · link ${SITE}/new: quay.png`,
        "  alt: The new quay",
        "rounded rectangle · x 10.30 y 6.00 w 2.50 h 0.80: No link here",
      ].join("\n"),
    );
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    const now = await reread(file, 1);
    expect(now).toContain(`· link ${SITE}/map · words 000000 on FFFFFF: See the map\n`);
    expect(now).toMatch(/picture "[^"]*" [^\n]* · link https:\/\/pebblewharf\.example\/new\n/u);
    expect(now.split("\n").find((l) => l.endsWith(": No link here"))).not.toContain("link http");
    expect(pieces(file).filter(([, to]) => to === `${SITE}/crew`)).toHaveLength(2);
  });

  it("to no whole address is named with what to write, and the line's words are written", async () => {
    const file = await opened();
    edit(file, 1, /: Ask the crew$/u, (l) =>
      l.replace(`${SITE}/crew`, "pebblewharf.example/team").replace("Ask the", "Meet the"),
    );
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(
      /"pebblewharf\.example\/team", which is no whole address; expected [^\n]*https:\/\//u,
    );
    expect(pieces(file)).toContainEqual(["Rounded Rectangle 4", `${SITE}/crew`]);
    expect(await reread(file, 1)).toMatch(
      /link https:\/\/pebblewharf\.example\/crew [^\n]*: Meet the crew\n/u,
    );
  });

  it("on a table's line is refused with where a link goes", async () => {
    const file = await opened();
    edit(file, 2, /table 2 × 2/u, (l) => `${l} · link ${SITE}/dates`);
    const s = await ao("save", file);
    expect(s.exit).toBe(1);
    expect(s.text).toContain("write the link on words of the slide, as [words](https://…)");
  });
});
