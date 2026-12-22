// A slide's number takes the colour its new layout gives it, on a slide whose layout changes from white to dark or
// back, where it kept the colour of the layout it was made on, dark grey on the dark; a colour of its own stays.
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const HARD = /hard to read|hardly read/u;
const slide = (layout: string, title: string): string =>
  `# slide · layout "${layout}"\ntitle: ${title}\ncontent:\n  • Glaze the last two shelves\n`;
/** The colour of slide `n`'s number, by its slot. */
const number = (file: string, n: number): string | undefined =>
  /type="slidenum"><a:rPr[^>]*><a:solidFill><a:schemeClr val="(\w+)"/u.exec(slideXml(file, n))?.[1];

describe("a slide's number on a dark layout and on a white one", () => {
  it("is in the colour of the layout the slide changes to", async () => {
    const { file } = await newDeck(slide("Title and Content", "What we ask"));
    edit(file, 2, /^# /u, (l) => l.replace('"Title and Content"', '"Closing"'));
    const dark = await ao("save", file);
    const [ink, hard] = [number(file, 2), HARD.test(dark.text)];
    edit(file, 2, /^# /u, (l) => l.replace('"Closing"', '"Title and Content"'));
    const white = await ao("save", file);
    expect([ink, hard, number(file, 2), HARD.test(white.text)]).toEqual(["bg2", false, "tx1", false]);
  });

  it("keeps a colour of its own", async () => {
    const { file } = await newDeck(slide("Title and Content", "What we ask"));
    edit(file, 2, /slide number/u, (l) => `${l.replace(": ⟦", " · words FFC000 on 14304A: ⟦")}`);
    edit(file, 2, /^# /u, (l) => l.replace('"Title and Content"', '"Closing"'));
    await ao("save", file);
    expect(slideXml(file, 2)).toMatch(/type="slidenum"><a:rPr[^>]*><a:solidFill><a:srgbClr val="FFC000"/u);
  });
});
