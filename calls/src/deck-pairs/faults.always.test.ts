// What once harmed somebody's deck when two versions of it were compared or joined, by what it was.
import { expect, test } from "vitest";
import { harbour } from "../testing/deck.ts";
import { changes, club, joined, said, SLIDE, SLIDES, told } from "../testing/deck-pairs.ts";
import { anew, bullets, deck, image, partNames, partOf, picture, rewritten, shape, table, title, type Slide } from "../testing/decks.ts";
import { BY, changed, reading } from "../testing/edits.ts";

test("a line of a slide has no sum, day or period that neither hand wrote, and what is changed near other changes is the caller's to decide", async () => {
  const LINES = ["The fee is £612.40 in all", "Handed over on 3 March", "Open from 1 March to 3 April", "The loft of the club is swept weekly"];
  const slides = (...lines: readonly string[]): Uint8Array => deck([{ id: 256, shapes: title("Boat club") + bullets(...lines) }]);
  const texts = (file: Uint8Array): string[] => [...partOf(file, SLIDE(1)).matchAll(/<a:p>.*?<\/a:p>/gsu)].map((p) => [...p[0].matchAll(/<a:t>(.*?)<\/a:t>/gsu)].map((t) => t[1]).join("")).slice(1);
  const one = ["The fee is £634.40 in all", "Handed over on 3 April", "Open from 2 March to 3 April", "The shed of the club is swept weekly"];
  const other = ["The fee is £612.90 in all", "Handed over on 5 March", "Open from 1 March to 4 April", "The loft of the club is swept daily"];
  for (const [prefer, stands] of [["theirs", one], ["now", other]] as const) {
    const r = await joined(slides(...LINES), slides(...one), slides(...other), { prefer });
    expect(texts(r.file)).toEqual([...stands.slice(0, 3), "The shed of the club is swept daily"]);
    expect(r.clashes.map((c) => c.stands)).toEqual([prefer, prefer, prefer]);
  }
});

test("words that one hand wrote in a line, a row, a box or a slide that the other took out stand, whoever is preferred", async () => {
  const [first, second, third] = SLIDES as readonly [Slide, Slide, Slide];
  const fees = (rows: readonly (readonly string[])[]): Uint8Array => deck([first, { id: 257, shapes: title("Fees") + table(4, rows) }, third]);
  const cases: readonly (readonly [wrote: Uint8Array, without: Uint8Array, slide: number, words: string])[] = [
    [said(club, 1, "Keys hang in the shed", "Keys hang in the loft"), deck([{ id: 256, shapes: title("Boat club") + bullets("Fees rise by 3% for all of the boats", "The slip stays free") + shape({ id: 5, at: [1, 5, 3, 1], words: ["Ask at the gate"] }) }, second, third]), 1, "in the loft"],
    [said(club, 1, "Ask at the gate", "Ask at the pier"), deck([{ id: 256, shapes: title("Boat club") + bullets("Fees rise by 3% for all of the boats", "The slip stays free", "Keys hang in the shed") }, second, third]), 1, "Ask at the pier"],
    [said(club, 2, ">80<", ">85<"), fees([["Boat", "Fee"], ["Gig", "120"]]), 2, ">85<"],
    [said(club, 2, ">80<", ">85<"), fees([["Boat"], ["Gig"], ["Skiff"]]), 2, ">85<"],
    [said(club, 3, "North pier", "South pier"), deck([first, second]), 3, "South pier"],
  ];
  for (const [wrote, without, slide, words] of cases)
    for (const prefer of ["now", "theirs"] as const) {
      const [back, stays] = [await joined(club, wrote, without, { prefer }), await joined(club, without, wrote, { prefer })];
      expect([partOf(back.file, SLIDE(slide)).includes(words), back.clashes.map((c) => [c.stands, c.now])]).toEqual([true, [["theirs", null]]]);
      expect((await joined(club, wrote, back.file, { prefer })).changes).toEqual([]);
      expect([Buffer.compare(stays.file, wrote), stays.clashes.map((c) => [c.stands, c.theirs])]).toEqual([0, [["now", null]]]);
    }
});

test("a new slide stands in the section of the slide before it, and a link to it leads there", async () => {
  const SECTIONS = '<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p14:section name="Start" id="{11111111-1111-1111-1111-111111111111}"><p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst></p14:section><p14:section name="Rest" id="{22222222-2222-2222-2222-222222222222}"><p14:sldIdLst><p14:sldId id="257"/><p14:sldId id="258"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst></p:presentation>';
  const now = rewritten(club, "/ppt/presentation.xml", (xml) => xml.replace("</p:presentation>", SECTIONS));
  const [first, second, third] = SLIDES as readonly [Slide, Slide, Slide];
  const link = deck([first, { id: 300, shapes: title("Tides") }, second, third]);
  const rel = '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide2.xml"/></Relationships>';
  const linked = rewritten(rewritten(link, "/ppt/slides/_rels/slide1.xml.rels", (xml) => xml.replace("</Relationships>", rel)), SLIDE(1), (xml) => xml.replace('<p:cNvPr id="5" name="Box 5"/>', '<p:cNvPr id="5" name="Box 5"><a:hlinkClick r:id="rId9" action="ppaction://hlinksldjump"/></p:cNvPr>'));
  const both = await joined(club, linked, now);
  const list = partOf(both.file, "/ppt/presentation.xml");
  expect([...list.matchAll(/<p14:section name="(\w+)".*?<\/p14:section>/gsu)].map((m) => [m[1], [...m[0].matchAll(/sldId id="(\d+)"/gu)].map((x) => x[1])])).toEqual([["Start", ["256", "300"]], ["Rest", ["257", "258"]]]);
  const target = partNames(both.file).filter((n) => /\/slides\/slide\d+\.xml$/u.test(n)).find((n) => partOf(both.file, n).includes("Tides"));
  expect(partOf(both.file, "/ppt/slides/_rels/slide1.xml.rels")).toContain(`Target="${target?.split("/").at(-1)}"`);
});

test("slides and boxes that both hands put in under one number both stand, and `movedFromTheirs` says which number that of theirs has now", async () => {
  const slides = (words: string): Uint8Array => deck([...SLIDES, { id: 259, shapes: title(words) + bullets(`About ${words}`) }]);
  const both = await joined(club, slides("Hull"), slides("Leeds"));
  expect([both.moved, both.movedFromTheirs]).toEqual([[], [{ slideId: 259, shape: null, to: { slideId: 260, shape: null } }]]);
  const boxes_ = (words: string): Uint8Array => said(club, 3, "</p:spTree>", `${shape({ id: 9, at: [words.length, 5, 3, 1], words: [words] })}</p:spTree>`);
  const box = await joined(club, boxes_("Call York"), boxes_("Call Leeds"));
  expect([box.moved, box.movedFromTheirs]).toEqual([[], [{ slideId: 258, shape: 9, to: { slideId: 258, shape: 10 } }]]);
  expect([box.clashes, partOf(box.file, SLIDE(3)).match(/Call \w+/gu)]).toEqual([[], ["Call Leeds", "Call York"]]);
});

test("a picture that is taken out, or exchanged for another, leaves no image in the file", async () => {
  const shown = (n: number | null): Uint8Array => deck([...SLIDES.slice(0, 2), { id: 258, shapes: title("Berths") + (n === null ? "" : picture(6, "rId7", [1, 2, 3, 2])), ...(n === null ? {} : { media: { rId7: image(n) } }) }]);
  const images = (file: Uint8Array): string[] => partNames(file).filter((n) => n.includes("/media/"));
  expect(images((await joined(shown(1), rewritten(shown(1), SLIDE(3), (xml) => xml.replace(/<p:pic>.*<\/p:pic>/su, "")), shown(1))).file)).toEqual([]);
  const other = await joined(shown(1), shown(2), said(shown(1), 1, "3%", "4%"));
  expect([images(other.file).length, told(await changes(shown(2), other.file)).length]).toEqual([1, 1]);
});

test("a whole line that is made bold is bold with the words the other hand wrote in it", async () => {
  const bold = await joined(club, rewritten(club, SLIDE(3), (xml) => xml.replace("<a:r><a:t>North pier", '<a:r><a:rPr b="1"/><a:t>North pier')), said(club, 3, "North pier", "North pier in June"));
  expect((await changes(club, bold.file)).at(-1)?.now).toContain("**North pier in June**");
});

test("what another program spells its own way is no change, bullets written out among it, and one hand's edit in its file is", async () => {
  expect(await changes(club, anew(club, 3))).toEqual([]);
  const bulleted = rewritten(club, SLIDE(1), (xml) => xml.replaceAll(/<a:p>(?=<a:r>.{0,80}(?:Fees|slip|Keys))/gsu, '<a:p><a:pPr marL="228600" indent="-228600"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>'));
  expect(told(await changes(club, bulleted))).toEqual([]);
  expect(told(await changes(club, said(anew(club, 3), 1, " stays", " is")))).toEqual(["text • The slip stays free → • The slip is free"]);
});

test("a copied slide is one change, in what change says and in what compare finds", async () => {
  const file = harbour();
  const slide = (await reading(file)).facts.slides[2]?.line ?? "";
  // `changed` holds the two lists against each other.
  expect((await changed(file, [{ like: slide, after: slide }], BY)).changes.map((c) => [c.kind, c.slide])).toEqual([["added", 4]]);
});
