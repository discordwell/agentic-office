// A slide's own background is on its first line, and the words that stand on it are written in the colour that reads
// there.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { box } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng } from "./testing/png.ts";
import { boxOf, contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("a colour or a picture", () => {
  const bg = (fill: string): string => `<p:bg><p:bgPr>${fill}<a:effectLst/></p:bgPr></p:bg>`;

  const solid = (rgb: string): string => `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;

  const RISE = `<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="F0EBD5"/></a:gs><a:gs pos="100000"><a:srgbClr val="D1C39F"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>`;

  const put = (xml: string, fill: string): string => xml.replace(/<p:cSld([^>]*)>/u, `<p:cSld$1>${bg(fill)}`);

  /** Four slides: a colour of its own, a gradient of its own, its layout's colour, and its master's alone. */
  async function tides(): Promise<string> {
    const slide = (title: string) => ({ layout: "Title Only" as const, pieces: [titleOf(title)] });
    const flood = { layout: "Blank" as const, pieces: [boxOf("Words", 1, "Flood")] };
    const plain = smallDeck("Tides", [slide("Ebb"), slide("Slack"), flood, slide("Neap")]);
    const own = partsRewritten(plain, (d) => d.slides.slice(0, 2).map((s) => s.part), (xml) => put(xml, xml.includes(">Ebb<") ? solid("0C2340") : RISE));
    const file = written("Tides.pptx", partsRewritten(own, (d) => d.masters.flatMap((m) => m.layouts).filter((l) => l.name === "Blank").map((l) => l.part), (xml) => put(xml, solid("1F3A5F"))));
    writeFileSync(join(dirname(file), "low tide.png"), bandPng(80, 80, 18, 80));
    await ao("open", file);
    return file;
  }

  const head = (file: string, n: number): string => readFileSync(slidePath(file, n), "utf8").split("\n")[0] ?? "";

  const slideXml = (file: string, n: number): string => deckPart(file, `/ppt/slides/slide${n}.xml`);

  const ground = (file: string, n: number): string => /<p:cSld[^>]*>\s*(<p:bg>.*?<\/p:bg>)\s*<p:spTree>/su.exec(slideXml(file, n))?.[1] ?? "";

  it("shows a slide's own background and its layout's, and none that is the master's", async () => {
    const file = await tides();
    expect(head(file, 1)).toMatch(/ · layout "Title Only" · background 0C2340$/u);
    expect(head(file, 2)).toMatch(/ · background gradient F0EBD5 to D1C39F$/u);
    expect(head(file, 3)).toMatch(/ · background 1F3A5F from its layout$/u);
    expect(head(file, 4)).toMatch(/ · layout "Title Only"$/u);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("takes a colour and a picture typed on a slide's first line, and its own off", async () => {
    const file = await tides();
    edit(file, 4, /^# /u, (l) => `${l} · background accent2`);
    edit(file, 2, /^# /u, (l) => l.replace(/ · background .*$/u, " · background low tide.png"));
    edit(file, 1, /^# /u, (l) => l.replace(/ · background .*$/u, ""));
    const saved = await ao("save", file);
    expect(saved.text).toMatch(/^Saved Tides\.pptx: 3 changes written\./u);
    expect(ground(file, 4)).toBe(bg('<a:solidFill><a:schemeClr val="accent2"/></a:solidFill>'));
    // The image is square and the slide 16 by 9: it runs past the top and the foot alike, so that nothing is drawn wide.
    expect(ground(file, 2)).toMatch(/<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId\d+"\/><a:srcRect\/><a:stretch><a:fillRect t="-38889" b="-38889"\/><\/a:stretch><\/a:blipFill>/u);
    expect(slideXml(file, 1)).not.toContain("<p:bg>");
    // Its clear top runs past the slide's, so that the title stands on the dark band under it.
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/ title · .* on the slide's background picture \(1F4E79 there\)/u);
    for (const n of [1, 2, 4]) expect((await reread(file, n)).split("\n")[0]).toBe(head(file, n));
    expect(head(file, 4)).toMatch(/ · background accent2$/u);
    expect(head(file, 2)).toMatch(/ · background picture image1\.png$/u);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("takes one on a new slide, on its first line or on a line under it", async () => {
    const file = await tides();
    const slides = join(`${file}.ao`, "slides");
    writeFileSync(join(slides, "05.md"), '# slide · layout "Title Only" · background 0C2340\ntitle: Springs\n');
    writeFileSync(join(slides, "06.md"), '# slide · layout "Title Only"\ntitle: Moon\nbackground · fill navy\n');
    writeFileSync(join(slides, "07.md"), '# slide · layout "Title Only"\nbackground: low tide.png\ntitle: Shore\n');
    const saved = await ao("save", file);
    expect(saved.text).not.toMatch(/ot written/u);
    expect(ground(file, 5)).toBe(bg(solid("0C2340")));
    expect(ground(file, 6)).toBe(bg(solid("000080")));
    expect(ground(file, 7)).toContain("<a:blipFill");
  });

  it("puts no fill behind words typed as standing on the background the same save gives", async () => {
    const file = await tides();
    edit(file, 4, /^# /u, (l) => `${l} · background 0C2340`);
    edit(file, 4, / title /u, (l) => l.replace(/ · words \S+ on [^:·]+|$/u, " · words FFFFFF on 0C2340"));
    writeFileSync(join(`${file}.ao`, "slides", "05.md"), '# slide · layout "Title Only" · background 0C2340\ntitle · words FFFFFF on 0C2340: Springs\ntext box · x 1.00 y 3.00 w 4.00 h 0.50 · words FFFFFF on 0C2340: Twice a month\n');
    expect((await ao("save", file)).text).not.toMatch(/ot written|filled with/u);
    // Words in the deck's own colour could not be read there, so that white is no colour to answer.
    expect(readFileSync(slidePath(file, 5), "utf8")).not.toContain("⚑ in colour");
    for (const n of [4, 5]) {
      expect(slideXml(file, n).match(/<p:spPr\b.*?(?:\/>|<\/p:spPr>)/gsu)?.join("")).not.toContain("0C2340");
      expect(slideXml(file, n)).toMatch(/<a:solidFill><a:(?:srgbClr val="FFFFFF"|schemeClr val="(?:lt1|bg1)")\/>/u);
    }
  });
});

describe("a dark one", () => {
  const FAINT = /hard to read|hardly read/u;

  const place = (file: string, n: number, type: string): string =>
    (deckPart(file, `/ppt/slides/slide${n}.xml`).match(/<p:sp>.*?<\/p:sp>/gsu) ?? []).find((s) => s.includes(`type="${type}"`)) ?? "";

  const BG1 = '<a:schemeClr val="bg1"/>';

  const ground = (file: string, n: number, words: string): void => edit(file, n, /^# /u, (l) => `${l.replace(/ · background .*$/u, "")}${words}`);

  async function made(): Promise<string> {
    const file = join(dirname(written("Seed.txt", new Uint8Array())), "Kiln.pptx");
    await ao("new", file);
    return file;
  }

  it("writes a new dark slide's title, text and number in the colour that reads on it, and a light one's as its layout has them", async () => {
    const file = await made();
    const slide = (name: string, head: string): void =>
      writeFileSync(join(`${file}.ao`, "slides", name), `# slide · layout "Title and Content"${head}\ntitle: Firing the kiln\nbody:\n- Stack it at noon\n  - Bone dry first\n`);
    slide("02.md", " · background 14304A");
    const saved = await ao("save", file);
    expect(saved.text).not.toMatch(FAINT);
    expect(saved.text).toMatch(/background set to 14304A\n {2}its title, content and slide number, which state no colour, are written in bg1, which reads on it\n/u);
    const dark = await reread(file, 2);
    expect(dark).not.toMatch(FAINT);
    for (const type of ["title", "sldNum"]) expect(place(file, 2, type)).toContain(BG1);
    // The next slide of the layout carries the number of the one before it.
    slide("03.md", "");
    const next = await ao("save", file);
    expect(next.text).not.toMatch(FAINT);
    for (const type of ["title", "sldNum"]) expect(place(file, 3, type)).not.toContain(BG1);
    expect(await reread(file, 3)).not.toMatch(FAINT);
  });

  const standing = async (): Promise<string> => {
    const file = written(
      "Kiln.pptx",
      smallDeck("Kiln", [
        { layout: "Title and Content", pieces: [titleOf("Firing the kiln"), contentOf(["Stack it at noon"])] },
        { layout: "Title and Content", pieces: [titleOf("Dry clay", { color: { rgb: "14304A" } }), contentOf(["Open it on the third day"])] },
        { layout: "Title and Content", pieces: [{ kind: "shape", name: "Card", geom: "rect", box: box(0, 0, 13.33, 1.7), fill: { slot: "lt2" } }, titleOf("Glaze"), contentOf(["Two coats"])] },
      ]),
    );
    await ao("open", file);
    return file;
  };

  it("does it on a slide that stands, and takes it off again on a light background or none", async () => {
    const file = await standing();
    const was = place(file, 1, "title");
    for (const [light, says] of [[" · background FFF8E7", /background set to FFF8E7\n {2}its title and content are in their layout's colours again\n/u], ["", /background taken off.*\n {2}its title and content are in their layout's colours again\n/u]] as const) {
      ground(file, 1, " · background 14304A");
      const dark = await ao("save", file);
      expect(dark.text).toMatch(/background set to 14304A\n {2}its title and content, which state no colour, are written in bg1, which reads on it\n/u);
      expect(dark.text).not.toMatch(FAINT);
      expect(place(file, 1, "title")).toContain(BG1);
      ground(file, 1, light);
      const back = await ao("save", file);
      expect(back.text).toMatch(says);
      expect(place(file, 1, "title")).not.toContain("solidFill");
      expect(await reread(file, 1)).not.toMatch(FAINT);
    }
    expect(was).not.toContain("solidFill");
  });

  it("leaves a colour somebody typed, with its ⚑, and words that stand on a card", async () => {
    const file = await standing();
    ground(file, 2, " · background 14304A");
    ground(file, 3, " · background 14304A");
    const saved = await ao("save", file);
    expect(saved.text).toMatch(/slide \{\w+\}'s background set to 14304A\n {2}its content, which states no colour, is written in bg1, which reads on it\n/u);
    expect(place(file, 2, "title")).not.toContain(BG1);
    expect(place(file, 3, "title")).not.toContain(BG1);
    expect(readFileSync(slidePath(file, 2), "utf8")).toMatch(/\} title · .*: Dry clay\n {2}⚑ .*(?:hard to|hardly) read/u);
    expect(readFileSync(slidePath(file, 3), "utf8")).not.toMatch(FAINT);
  });
});
