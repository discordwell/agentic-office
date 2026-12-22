// A slide that came with a fault of its own, a name in its part for what the deck does not hold, takes every edit of its
// other lines, and so does a deck whose sections list a slide that is gone, one with two slides of one id, a table with a
// cell too few in a row, or one that states no widths: the fault stays as it was, stops no save, and is named by none. What
// cannot be written there, as a colour into a theme that is gone, is refused in a line.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml, relationshipsPartOf, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";
import { boxOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const PART = "/ppt/slides/slide2.xml" as PartName;
const SLIDE = ['# slide · layout "Title and Content"', "title: Hedges", "content:", "  - Cut in March", "  - Rake the lane"].join("\n");
const PICTURE = `<p:pic><p:nvPicPr><p:cNvPr id="90" name="Picture 9" descr="A lane"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId98"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="9000000" y="5000000"/><a:ext cx="900000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
const effect = (spid: string): string =>
  `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:par><p:cTn id="2" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:childTnLst><p:set><p:cBhvr><p:cTn id="3" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="${spid}"><p:txEl><p:pRg st="1" end="6"/></p:txEl></p:spTgt></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
const list = (xml: string): string => /<p:cNvPr id="(\d+)"/u.exec(xml.split("<p:sp>").find((x) => x.includes("Rake the lane")) ?? "")?.[1] ?? "";

it.each<[string, string, (xml: string) => string]>([
  ["a picture whose file the deck lacks", 'r:embed="rId98"', (x) => x.replace("</p:spTree>", `${PICTURE}</p:spTree>`)],
  ["an animation of more bullets than its list has", '<p:pRg st="1" end="6"/>', (x) => x.replace("</p:sld>", `${effect(list(x))}</p:sld>`)],
])("saves a new title beside %s", async (_, held, faulty) => {
  const { file } = await newDeck(SLIDE);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, PART) : undefined;
  if (!opened.ok || read?.ok !== true) throw new Error("the slide does not read");
  const r = replaceParts(opened.doc, [{ part: PART, text: faulty(read.xml.text) }]);
  if (!r.ok) throw new Error(r.refusal.reason);
  const deck = written("Lanes.pptx", savePackage(r.doc));
  await ao("open", deck);
  const path = slidePath(deck, 2);
  writeFileSync(path, readFileSync(path, "utf8").replace("Hedges", "Hedge care"));
  const s = await ao("save", deck);
  expect(s.exit, s.text).toBe(0);
  expect(slideXml(deck, 2)).toContain("Hedge care");
  expect(slideXml(deck, 2)).toContain(held);
});

it("saves words, a new slide and one less in a deck whose sections list a slide that is gone", async () => {
  const slides = ["Hedges", "Ditches", "Gates"].map((t) => ({ layout: "Title Only" as const, pieces: [titleOf(t), boxOf("Said", 3, `${t} in March`)] }));
  // Slide 700 of three is the one that is gone.
  const deck = written("Lanes.pptx", smallDeck("Lanes", slides, [], [], [{ name: "Care", slides: [0, 1, 2, 700] }]));
  await ao("open", deck);
  const [one, two] = [slidePath(deck, 1), slidePath(deck, 2)];
  writeFileSync(join(dirname(one), "01a.md"), readFileSync(one, "utf8").replaceAll("Hedges", "Verges"));
  writeFileSync(one, readFileSync(one, "utf8").replace("Hedges in March", "Hedges in April"));
  rmSync(two);
  const s = await ao("save", deck);
  expect(s.exit, s.text).toBe(0);
  expect([1, 2, 3, 4].flatMap((n) => /<a:t>([^<]* in [^<]*)</u.exec(deckPart(deck, `/ppt/slides/slide${n}.xml`))?.[1] ?? [])).toEqual(["Hedges in April", "Gates in March", "Verges in March"]);
});

const LIST = "/ppt/presentation.xml" as PartName;
const idsOf = (deck: string): string[] => [...deckPart(deck, LIST).matchAll(/<p:sldId [^>]*?\bid="(\d+)"/gu)].map((m) => m[1] ?? "");

it("tells two slides of one id apart, and gives each its own once a slide is added", async () => {
  const slides = ["Hedges", "Ditches", "Gates"].map((t) => ({ layout: "Title Only" as const, pieces: [titleOf(t), boxOf("Said", 3, `${t} in March`)] }));
  const deck = written("Lanes.pptx", partsRewritten(smallDeck("Lanes", slides), () => [LIST], (xml) => xml.replace(/(<p:sldId [^>]*?\bid=")257"/u, '$1256"')));
  const opened = await ao("open", deck);
  expect(opened.exit, opened.text).toBe(0);
  const two = slidePath(deck, 2);
  writeFileSync(two, readFileSync(two, "utf8").replace("Ditches in March", "Ditches in April"));
  const words = await ao("save", deck);
  expect(words.exit, words.text).toBe(0);
  expect([1, 2, 3].map((n) => /<a:t>([^<]* in [^<]*)</u.exec(slideXml(deck, n))?.[1])).toEqual(["Hedges in March", "Ditches in April", "Gates in March"]);
  expect(idsOf(deck)).toEqual(["256", "256", "258"]);
  writeFileSync(join(dirname(two), "02a.md"), '# slide · layout "Title Only"\ntitle: Verges\n');
  const added = await ao("save", deck);
  expect(added.exit, added.text).toBe(0);
  expect(new Set(idsOf(deck)).size).toBe(4);
});

it("saves words in a deck with a slide of an id lower than PowerPoint gives", async () => {
  const slides = ["Hedges", "Ditches"].map((t) => ({ layout: "Title Only" as const, pieces: [titleOf(t)] }));
  const deck = written("Lanes.pptx", partsRewritten(smallDeck("Lanes", slides), () => [LIST], (xml) => xml.replace(/(<p:sldId [^>]*?\bid=")257"/u, '$15"')));
  await ao("open", deck);
  const two = slidePath(deck, 2);
  writeFileSync(two, readFileSync(two, "utf8").replace("Ditches", "Drains"));
  const s = await ao("save", deck);
  expect(s.exit, s.text).toBe(0);
  expect([slideXml(deck, 2).includes("Drains"), idsOf(deck)]).toEqual([true, ["256", "5"]]);
});

it("saves words beside and in a table with a cell too few in one row, and names that row in no save", async () => {
  const table: GPiece = { kind: "table", name: "Hedges", box: box(1, 2, 8, 1.5), rows: [["Lane", "Length", "Cut"], ["North", "90 m", "March"], ["South", "70 m", "April"]] };
  const whole = smallDeck("Lanes", [{ layout: "Title Only", pieces: [titleOf("Hedges"), table] }]);
  const deck = written("Lanes.pptx", partsRewritten(whole, (d) => d.slides.map((x) => x.part), (xml) => xml.replace(/<a:tc>(?:(?!<a:tc>)[\s\S])*April[\s\S]*?<\/a:tc>/u, "")));
  await ao("open", deck);
  for (const [from, to] of [["Hedges", "Hedge care"], ["90 m", "95 m"]] as const) {
    const path = slidePath(deck, 1);
    writeFileSync(path, readFileSync(path, "utf8").replace(from, to));
    const s = await ao("save", deck);
    expect({ exit: s.exit, named: s.text.split("\n").filter((l) => /not written|cells each/iu.test(l)) }).toEqual({ exit: 0, named: [] });
    expect(slideXml(deck, 1)).toContain(to);
  }
});

it("shares a table's frame among its columns where it states no widths, and takes a new row there", async () => {
  const table: GPiece = { kind: "table", name: "Hedges", box: box(1, 2, 8, 1), rows: [["Lane", "Length"], ["North", "90 m"]] };
  const whole = smallDeck("Lanes", [{ layout: "Title Only", pieces: [titleOf("Hedges"), table] }]);
  const deck = written("Lanes.pptx", partsRewritten(whole, (d) => d.slides.map((x) => x.part), (xml) => xml.replace(/<a:gridCol\b[^>]*?(?:\/>|>[\s\S]*?<\/a:gridCol>)/gu, "")));
  expect(slideXml(deck, 1)).not.toContain("gridCol");
  await ao("open", deck);
  const path = slidePath(deck, 1);
  writeFileSync(path, readFileSync(path, "utf8").replace(/(\n *\|[^\n]*North[^\n]*)/u, "$1\n  | South | 70 m |"));
  const s = await ao("save", deck);
  expect(s.exit, s.text).toBe(0);
  const xml = slideXml(deck, 1);
  expect(xml).toContain("South");
  expect([...xml.matchAll(/<a:gridCol w="(\d+)"/gu)].map((m) => Number(m[1]) / 914_400)).toEqual([4, 4]);
});

it("saves words in a deck whose theme is not in the file, and says so of a colour typed for that theme", async () => {
  const whole = smallDeck("Lanes", [{ layout: "Title Only", pieces: [titleOf("Hedges")] }]);
  const lost = (xml: string): string => xml.replace(/theme1\.xml/u, "theme7.xml");
  const deck = written("Lanes.pptx", partsRewritten(whole, (d) => d.masters.map((m) => relationshipsPartOf(m.part)), lost));
  await ao("open", deck);
  const [slide, theme] = [slidePath(deck, 1), join(`${deck}.ao`, "theme.md")];
  writeFileSync(slide, readFileSync(slide, "utf8").replace("Hedges", "Hedge care"));
  const words = await ao("save", deck);
  expect(words.exit, words.text).toBe(0);
  writeFileSync(theme, readFileSync(theme, "utf8").replace(/accent1 \w{6}/u, "accent1 336699"));
  const colour = await ao("save", deck);
  expect(colour.exit, colour.text).toBe(1);
  expect(colour.text).toMatch(/theme\.md line \d+: .*the deck's theme is not in the file/u);
});
