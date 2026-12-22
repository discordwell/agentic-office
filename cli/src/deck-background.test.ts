// A slide's own background on its file's first line: a colour, a gradient or a picture the file holds, and its
// layout's where that differs from the master's. A save takes a colour or an image file typed there, on a slide that
// stands and on a new one, and puts the layout's back where the words are deleted.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bandPng } from "./testing/png.ts";
import { boxOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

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

it("says what a background may be where the words name none, and writes the slide's other lines", async () => {
  const file = await tides();
  edit(file, 4, /^# /u, (l) => `${l} · background stormy`);
  edit(file, 4, /Neap/u, (l) => l.replace("Neap", "Neap tide"));
  const saved = await ao("save", file);
  expect(saved.text).toMatch(/not written: "stormy" is no background: write a colour, `background 0C2340`, or an image file, `background photo\.png`/u);
  expect(slideXml(file, 4)).toContain("Neap tide");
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

it("draws the words, the chart and the line of a new dark slide in what reads on it", async () => {
  const file = await tides();
  const body = [
    "text box · x 7.40 y 1.90 w 4.60 h 0.60: The dock is quiet after one",
    "text box · x 7.40 y 2.70 w 4.60 h 0.60 · fill FFFFFF: Bring a lamp",
    "chart column · x 0.92 y 1.90 w 6.00 h 4.00",
    "  title: Crates by hour",
    "  categories: 22 · 23",
    '  series "Crates": 14 · 18',
    "  alt: Crates counted by hour",
    "arrow · x 7.40 y 5.40 w 3.00 h 0.00",
  ].join("\n");
  writeFileSync(join(`${file}.ao`, "slides", "04a.md"), `# slide · layout "Title Only" · background 0C2340\ntitle · words bg1: Night\n${body}\n`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/not written/iu);
  expect(exit).toBe(0);
  const xml = slideXml(file, 5);
  const ink = (words: string): string => /<a:r>(?:(?!<a:r>).)*$/su.exec(xml.slice(0, xml.indexOf(`<a:t>${words}`)))?.[0] ?? "";
  expect(ink("The dock is quiet")).toContain('<a:schemeClr val="bg1"/>');
  expect(ink("Bring a lamp")).not.toContain('<a:schemeClr val="bg1"/>');
  expect(xml).toMatch(/<p:cxnSp>.*<a:ln w="25400"><a:solidFill><a:schemeClr val="bg1"\/>/su);
  expect(deckPart(file, "/ppt/charts/chart1.xml")).toMatch(/<c:title>.*?<a:schemeClr val="bg1"\/>.*?<\/c:title>/su);
});
