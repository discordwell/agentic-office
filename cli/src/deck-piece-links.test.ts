// A click on a shape or a picture leads where its line says, and its copy's where the copy's line says.
import { writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { linkDeck, slideLinks } from "./testing/link-deck.ts";
import { framedSquarePng } from "./testing/png.ts";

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
  it("leads a picture and a new shape to a slide by its place", async () => {
    const file = await opened();
    edit(file, 1, /picture "Picture 5"/u, (l) => `${l} · link slide 2`);
    pieceAdded(file, 1, "rounded rectangle · x 5.00 y 6.60 w 2.50 h 0.60 · link #2: To the plan");
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(slideLinks(file, 1)).toEqual(expect.arrayContaining([["Picture 5", "slide2.xml"]]));
    expect(await reread(file, 1)).toMatch(/· link slide2\.xml[^\n]*: To the plan\n/u);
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
});
