// What join makes of two versions of a deck: both hands' work stands, the same words are the caller's to decide, one
// change can be taken back, and nothing is written that nobody changed.
import { expect, test } from "vitest";
import { change, compare, join, read, type DeckEdit, type JoinOptions } from "../index.ts";
import { diagrammed, harbour } from "../testing/deck.ts";
import { anew, bullets, deck, image, para, partNames, partOf, pasted, picture, rewritten, run, shape, table, title, withFont, type Slide } from "../testing/decks.ts";
import type { DeckChange, DeckJoined } from "../deck/types.ts";

const BY: JoinOptions = { author: "Ann Teal" };
async function joined(base: Uint8Array, theirs: Uint8Array, now: Uint8Array, more: Partial<JoinOptions> = {}): Promise<DeckJoined> {
  const r = await join({ base, theirs, now }, { ...BY, ...more });
  if (!r.ok || r.format !== "deck") throw new Error(JSON.stringify(r));
  return r;
}
async function changes(old: Uint8Array, now: Uint8Array): Promise<readonly DeckChange[]> {
  const r = await compare(old, now);
  if (!r.ok || r.format !== "deck") throw new Error(JSON.stringify(r));
  return r.changes;
}
const told = (cs: readonly DeckChange[]): string[] => cs.map((c) => `${c.kind} ${c.what ?? `${c.was ?? "-"} → ${c.now ?? "-"}`}`);

const SLIDES: readonly Slide[] = [
  { id: 256, shapes: title("Boat club") + bullets("Fees rise by 3% for all of the boats", "The slip stays free", "Keys hang in the shed") + shape({ id: 5, at: [1, 5, 3, 1], words: ["Ask at the gate"] }) },
  { id: 257, shapes: title("Fees") + table(4, [["Boat", "Fee"], ["Gig", "120"], ["Skiff", "80"]]) },
  { id: 258, shapes: title("Berths") + bullets("North pier") },
];
const club = deck(SLIDES);
const SLIDE = (n: number): string => `/ppt/slides/slide${n}.xml`;
const said = (file: Uint8Array, n: number, was: string, now: string): Uint8Array => rewritten(file, SLIDE(n), (xml) => xml.replace(was, now));

test("words of one line that each hand changed elsewhere, a cell, a place and a new slide all stand", async () => {
  const theirs = said(said(club, 1, "3%", "4%"), 2, ">120<", ">125<");
  const now = deck([
    { id: 256, shapes: title("Boat club") + bullets("Fees rise by 3% for all of the skiffs", "The slip stays free", "Keys hang in the shed") + shape({ id: 5, at: [2, 5, 3, 1], words: ["Ask at the gate"] }) },
    { id: 300, shapes: title("Tides") },
    { id: 257, shapes: title("Fees") + table(4, [["Boat", "Fee"], ["Gig", "120"], ["Punt", "60"], ["Skiff", "80"]]) },
    SLIDES[2] as Slide,
  ]);
  const both = await joined(club, theirs, now);
  expect(told(both.changes)).toEqual(["text • Fees rise by 3% for all of the skiffs → • Fees rise by 4% for all of the skiffs", "text 120 → 125"]);
  expect(both.clashes).toEqual([]);
  // What a program that shows theirs has still to take in is what the other hand did.
  expect(told(both.differs).sort()).toEqual(told(await changes(club, now)).map((x) => x.replaceAll("3%", "4%")).sort());
});

test("a line of a slide has a changed sum, and what the other hand typed on at the end, though a figure stands between", async () => {
  const base = deck([{ id: 256, shapes: title("Fees") + bullets("Pay £500 within 30 days of a notice") }]);
  const r = await joined(base, said(base, 1, "a notice", "a notice at the office"), said(base, 1, "£500", "£560"), { prefer: "theirs" });
  expect([partOf(r.file, SLIDE(1)).replace(/<[^>]*>/gu, ""), r.clashes]).toEqual([expect.stringContaining("Pay £560 within 30 days of a notice at the office"), []]);
});

test("the same words changed by both are the caller's to decide, and are told with all three texts", async () => {
  const [theirs, now] = [said(club, 1, "3%", "4%"), said(club, 1, "3%", "5%")];
  const [own, other] = [await joined(club, theirs, now), await joined(club, theirs, now, { prefer: "theirs" })];
  expect(own.clashes.map((c) => [c.base, c.theirs, c.now, c.stands])).toEqual([["• Fees rise by 3% for all of the boats", "• Fees rise by 4% for all of the boats", "• Fees rise by 5% for all of the boats", "now"]]);
  expect(own.file).toBe(now);
  expect([other.clashes[0]?.stands, partOf(other.file, SLIDE(1)).includes("4%")]).toEqual(["theirs", true]);
});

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

test("one change is taken back later, with everything written since staying", async () => {
  const after = said(said(club, 1, "3%", "4%"), 1, "stays free", "costs two pounds");
  const later = said(after, 3, "North pier", "South pier");
  const [fees] = await changes(club, after);
  const back = await joined(after, club, later, { only: [fees?.id ?? ""] });
  expect(told(back.changes)).toEqual(["text • Fees rise by 4% for all of the boats → • Fees rise by 3% for all of the boats"]);
  expect(partOf(back.file, SLIDE(1))).toContain("costs two pounds");
  // An id that is not there is told, and the others are done.
  const some = await joined(after, club, later, { only: ["none", fees?.id ?? ""] });
  expect([some.file, some.notes.map((n) => n.code)]).toEqual([back.file, ["change_unknown"]]);
});

test("only the part that a change is in is written anew", async () => {
  const both = await joined(club, said(club, 1, "3%", "4%"), said(club, 3, "North", "South"));
  const now = said(club, 3, "North", "South");
  expect(partNames(both.file).filter((p) => partOf(both.file, p) !== partOf(now, p))).toEqual([SLIDE(1)]);
});

test("a hand's edit in another program's copy comes over, and that program's spelling does not", async () => {
  const theirs = said(anew(club, 3), 1, " stays", " is");
  const now = said(club, 1, "gate", "pier");
  const both = await joined(club, theirs, now);
  expect(told(both.changes)).toEqual(["text • The slip stays free → • The slip is free"]);
  expect(partOf(both.file, SLIDE(1))).not.toMatch(/PlaceHolder|noStrike|spc=/u);
});

test("a slide from the other version brings its picture, under names and ids that are free", async () => {
  const theirs = deck([...SLIDES, { id: 259, shapes: title("Harbour") + picture(6, "rId7", [1, 2, 3, 2]), media: { rId7: image(3) } }]);
  const now = deck([...SLIDES, { id: 259, shapes: title("Tides") }]);
  const both = await joined(club, theirs, now);
  expect(both.changes.map((c) => [c.kind, c.now?.includes("Harbour")])).toEqual([["added", true]]);
  const names = partNames(both.file);
  expect([names.filter((n) => /\/slides\/slide\d+\.xml$/u.test(n)).length, names.filter((n) => n.includes("/media/")).length]).toEqual([5, 1]);
  const ids = [...partOf(both.file, "/ppt/presentation.xml").matchAll(/<p:sldId id="(\d+)"/gu)].map((m) => m[1]);
  expect(new Set(ids).size).toBe(5);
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

const MOVES = (id: number): string =>
  `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" nodeType="tmRoot"><p:childTnLst><p:seq><p:cTn id="2" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" presetID="1" presetClass="entr" nodeType="clickEffect"><p:childTnLst><p:set><p:cBhvr><p:cTn id="4" dur="1"/><p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl></p:cBhvr></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
test("a box that is taken out takes its movements along, and brings them when it is put back", async () => {
  const [first, ...rest] = SLIDES as readonly [Slide, ...Slide[]];
  const moving = deck([{ ...first, after: MOVES(5) }, ...rest]);
  const without = deck([{ id: 256, shapes: title("Boat club") + bullets("Fees rise by 3% for all of the boats", "The slip stays free", "Keys hang in the shed") }, ...rest]);
  const now = said(moving, 3, "North", "South");
  const out = await joined(moving, without, now);
  expect([told(out.changes).length, partOf(out.file, SLIDE(1)).includes("spTgt")]).toEqual([1, false]);
  const again = await joined(without, moving, out.file);
  expect(partOf(again.file, SLIDE(1))).toContain('<p:spTgt spid="5"/>');
});

const boxes = (first: string, second: string): string => shape({ id: 5, at: [1, 5, 3, 1], words: [first] }) + shape({ id: 6, at: [5, 5, 3, 1], words: [second] });
const grouped = (inside: string): string =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="9" name="Group 8"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="914400" y="4572000"/><a:ext cx="6400800" cy="914400"/><a:chOff x="914400" y="4572000"/><a:chExt cx="6400800" cy="914400"/></a:xfrm></p:grpSpPr>${inside}</p:grpSp>`;
test("boxes that one hand grouped while the other wrote in one are in the group once, as they read now, also when joined twice", async () => {
  const pier = (shapes: string): Uint8Array => deck([{ id: 256, shapes: title("Berths") + shapes }]);
  const [base, theirs, now] = [pier(boxes("North", "South")), pier(grouped(boxes("North", "South"))), pier(boxes("North pier", "South"))];
  const one = await joined(base, theirs, now);
  const xml = partOf(one.file, SLIDE(1));
  expect([xml.split("North pier").length - 1, xml.split("South").length - 1, one.changes.length]).toEqual([1, 1, 1]);
  expect(xml).toMatch(/<p:grpSp>.*North pier.*<\/p:grpSp>/su);
  expect((await joined(base, theirs, one.file)).changes).toEqual([]);
  // The grouping is one change, and taking it back leaves both boxes.
  const [group] = await changes(base, theirs);
  const back = partOf((await joined(theirs, base, one.file, { only: [group?.id ?? ""] })).file, SLIDE(1));
  expect([back.includes("grpSp>"), back.includes("North pier"), back.includes("South")]).toEqual([false, true, true]);
});

test("a line that one hand split while the other wrote in its second half is split, with those words, once", async () => {
  const theirs = said(club, 1, "Fees rise by 3% for all of the boats</a:t></a:r></a:p>", "Fees rise by 3%</a:t></a:r></a:p><a:p><a:r><a:t>for all of the boats</a:t></a:r></a:p>");
  const both = await joined(club, theirs, said(club, 1, "of the boats", "of the old boats"));
  const texts = [...partOf(both.file, SLIDE(1)).matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1]);
  expect([both.clashes, texts.slice(1, 3)]).toEqual([[], ["Fees rise by 3%", "for all of the old boats"]]);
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

test("a column put into cells that the other hand joined is under them", async () => {
  const fees = (rows: readonly (readonly string[])[]): Uint8Array => deck([{ id: 257, shapes: title("Fees") + table(4, rows) }]);
  const base = fees([["Boat", "Fee"], ["Gig", "120"]]);
  const join_ = said(base, 1, "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Boat</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc><a:tc>", '<a:tc gridSpan="2"><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Boat</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc><a:tc hMerge="1">');
  const both = await joined(base, fees([["Boat", "", "Fee"], ["Gig", "3", "120"]]), join_);
  const [head = ""] = partOf(both.file, SLIDE(1)).match(/<a:tr .*?<\/a:tr>/su) ?? [];
  expect([...head.matchAll(/<a:tc\b([^>]*)>/gu)].map((m) => m[1]?.trim())).toEqual(['gridSpan="3"', 'hMerge="1"', 'hMerge="1"']);
});

test("words that both hands write on at the end of one line are a clash, and one side's stand, however often it is joined", async () => {
  const [june, map] = [said(club, 3, "North pier", "North pier in June"), said(club, 3, "North pier", "North pier (see map)")];
  for (const [prefer, stands, gone] of [["now", "North pier (see map)", "in June"], ["theirs", "North pier in June", "(see map)"]] as const) {
    const both = await joined(club, june, map, { prefer });
    const words = partOf(both.file, SLIDE(3)).replace(/<[^>]*>/gu, "");
    expect([both.clashes.map((c) => c.stands), words.includes(stands), words.includes(gone)]).toEqual([[prefer], true, false]);
    expect((await joined(club, june, both.file, { prefer })).changes).toEqual([]);
  }
});

test("a chart whose title one hand changed and whose figures the other did has both, and each series is a clash of its own", async () => {
  const file = harbour();
  const read_ = await read(file);
  const chart = !read_.ok || read_.format !== "deck" ? undefined : read_.lines.find((l) => l.chart !== undefined);
  const edited = async (edit: { readonly title?: string; readonly boats?: readonly number[]; readonly guests?: readonly number[] }): Promise<Uint8Array> => {
    const series = [{ name: "Boats", values: edit.boats ?? [12, 30, 44] }, { name: "Guests", values: edit.guests ?? [40, 85, 120] }];
    const r = await change(file, [{ chart: chart?.line ?? "", series, ...(edit.title === undefined ? {} : { title: edit.title }) }], BY);
    if (!r.ok) throw new Error(JSON.stringify(r.refused));
    return r.file;
  };
  const drawn = async (deck_: Uint8Array): Promise<unknown> => {
    const r = await read(deck_);
    const c = !r.ok || r.format !== "deck" ? undefined : r.lines.find((l) => l.chart !== undefined)?.chart;
    return [c?.title, c?.series.map((s) => s.values)];
  };
  const [theirs, now] = [await edited({ title: "Boats and guests", guests: [40, 85, 125] }), await edited({ boats: [12, 31, 44], guests: [40, 85, 130] })];
  const both = await joined(file, theirs, now);
  expect(await drawn(both.file)).toEqual(["Boats and guests", [[12, 31, 44], [40, 85, 130]]]);
  expect(both.clashes.map((c) => [c.base?.slice(0, 30), c.theirs?.slice(0, 30), c.now?.slice(0, 30), c.stands])).toEqual([['series "Guests": 40 · 85 · 120', 'series "Guests": 40 · 85 · 125', 'series "Guests": 40 · 85 · 130', "now"]]);
  expect(await drawn((await joined(file, theirs, now, { prefer: "theirs" })).file)).toEqual(["Boats and guests", [[12, 31, 44], [40, 85, 125]]]);
});

test("a slide copied from another deck brings its master, layout and theme, and takes them along when it is taken back", async () => {
  const [theirs, now] = [pasted(club, { id: 400, shapes: title("Harbour") + bullets("From the harbour's deck") }), said(club, 3, "North", "South")];
  const both = await joined(club, theirs, now);
  expect(told(both.changes).map((x) => x.split("\n")[0])).toEqual(['added - → # slide · layout "Title and Content"']);
  const deck_ = await read(both.file);
  expect(deck_.ok && deck_.format === "deck" ? deck_.facts.themes.map((t) => t.bodyFont === "Georgia") : null).toEqual([false, true]);
  const back = await joined(theirs, club, both.file);
  expect(partNames(back.file).sort()).toEqual(partNames(now).sort());
});

test("a font packed in the deck comes with the words that are written in it, and goes with them", async () => {
  const lora = deck([...SLIDES, { id: 259, shapes: title("Harbour").replace("<a:t>Harbour", '<a:rPr lang="en-GB"><a:latin typeface="Lora"/></a:rPr><a:t>Harbour') }]);
  const [theirs, now] = [withFont(lora, "Lora"), said(club, 3, "North", "South")];
  const both = await joined(club, theirs, now);
  expect([partNames(both.file).filter((n) => n.endsWith(".fntdata")).length, partOf(both.file, "/ppt/presentation.xml").includes('<p:font typeface="Lora"/>')]).toEqual([1, true]);
  expect(partNames((await joined(theirs, club, both.file)).file).sort()).toEqual(partNames(now).sort());
  // Another change of the same two decks needs none.
  const other = withFont(said(club, 1, "gate", "pier"), "Lora");
  expect(partNames((await joined(club, other, now)).file).some((n) => n.endsWith(".fntdata"))).toBe(false);
});

test("one line of several that came over before is known again, and the others come to their places", async () => {
  const lines = (...words: readonly string[]): Uint8Array => deck([{ id: 256, shapes: title("Boat club") + bullets(...words) }]);
  const read_ = async (file: Uint8Array): Promise<unknown> => {
    const r = await read(file);
    return r.ok && r.format === "deck" ? r.lines.filter((l) => l.kind === "paragraph").map((l) => l.words) : null;
  };
  const [base, theirs] = [lines("Fees rise in May", "The slip stays free"), lines("Ask Ann", "Fees rise in May", "The slip stays free for boats")];
  expect(await read_((await joined(base, theirs, theirs)).file)).toEqual(await read_(theirs));
  expect(await read_((await joined(base, theirs, lines("Ask Ann", "Fees rise in May", "The slip stays free"))).file)).toEqual(await read_(theirs));
  expect(await read_((await joined(base, theirs, lines("Fees rise in May", "The slip stays free for boats"))).file)).toEqual(await read_(theirs));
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

test("a picture that is taken out leaves no image in the file, and a whole line that is made bold is bold with the words the other hand wrote in it", async () => {
  const [first, second] = SLIDES as readonly [Slide, Slide, Slide];
  const shown = (shapes: string): Uint8Array => deck([first, second, { id: 258, shapes: title("Berths") + shapes, media: { rId7: image(1) } }]);
  const out = await joined(shown(picture(6, "rId7", [1, 2, 3, 2])), rewritten(shown(picture(6, "rId7", [1, 2, 3, 2])), SLIDE(3), (xml) => xml.replace(/<p:pic>.*<\/p:pic>/su, "")), shown(picture(6, "rId7", [1, 2, 3, 2])));
  expect(partNames(out.file).filter((n) => n.includes("/media/"))).toEqual([]);
  const bold = await joined(club, rewritten(club, SLIDE(3), (xml) => xml.replace("<a:r><a:t>North pier", '<a:r><a:rPr b="1"/><a:t>North pier')), said(club, 3, "North pier", "North pier in June"));
  expect((await changes(club, bold.file)).at(-1)?.now).toContain("**North pier in June**");
});

test("what stands in the deck already is not taken for something else when more of the other version comes, or it comes again", async () => {
  const lines = (...words: readonly string[]): Uint8Array => deck([{ id: 256, shapes: title("Boat club") + bullets(...words) }]);
  const words = async (file: Uint8Array): Promise<unknown> => {
    const r = await read(file);
    return r.ok && r.format === "deck" ? r.lines.filter((l) => l.kind === "paragraph").map((l) => l.words) : null;
  };
  const twice = async (base: Uint8Array, theirs: Uint8Array, now: Uint8Array, prefer: "now" | "theirs" = "now"): Promise<unknown> => {
    const first = await joined(base, theirs, now, { prefer });
    expect((await joined(base, theirs, first.file, { prefer })).changes).toEqual([]);
    return words(first.file);
  };
  // A new line of one hand that the other's begins with is no part of it.
  expect(await twice(lines("One", "Two"), lines("One", "Fee 125", "Two"), lines("One", "Fee 12", "Two"))).toEqual(["One", "Fee 12", "Fee 125", "Two"]);
  expect(await twice(lines("Text is set to the left", "Two", "Three"), lines("Gig is set to the left", "Two", "Three"), lines("Two", "Text is set to the right", "Three"))).toEqual(["Two", "Gig is set to the right", "Three"]);
  expect(await twice(lines("My Bar Chart", "Two"), lines("My Chart", "Two"), lines("My new Bar Chart", "Two"), "theirs")).toEqual(["My new Bar Chart", "Two"]);
  // A slide that theirs took out, and of which now has a copy.
  const [first, second, third] = SLIDES as readonly [Slide, Slide, Slide];
  const both = await joined(club, deck([second, third]), deck([first, second, third, { ...first, id: 300 }]));
  expect((await joined(club, deck([second, third]), both.file)).changes).toEqual([]);
  // A row and a column of theirs, one after the other: the cell that is new in both ways has its words.
  const fees = (rows: readonly (readonly string[])[]): Uint8Array => deck([{ id: 257, shapes: title("Fees") + table(4, rows) }]);
  const [base, theirs] = [fees([["Boat", "Fee"], ["Gig", "120"]]), fees([["Boat", "Fee", "Days"], ["Gig", "120", "2"], ["Yawl", "180", "5"]])];
  let now = base;
  for (const c of await changes(base, theirs)) now = (await joined(base, theirs, now, { only: [c.id] })).file;
  expect(await changes(theirs, now)).toEqual([]);
});

test("a diagram that another program drew out as single shapes stays the diagram, once, and what somebody wrote beside it comes over", async () => {
  const base = diagrammed();
  const place = '<a:off x="914400" y="1828800"/><a:ext cx="3657600" cy="1828800"/>';
  const drawn = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="41" name="Diagram"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>${place}${place.replace("a:off", "a:chOff").replace("a:ext", "a:chExt")}</a:xfrm></p:grpSpPr>${["Spring", "Tar the hull", "Autumn"].map((w, k) => shape({ id: 42 + k, at: [1 + k, 2, 1, 1], words: [w] })).join("")}</p:grpSp>`;
  const frame = /<p:graphicFrame>.*?<\/p:graphicFrame>/su.exec(partOf(base, SLIDE(1)))?.[0] ?? "";
  const [x, y, w, h] = /<a:off x="(\d+)" y="(\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/u.exec(frame)?.slice(1).map(Number) as [number, number, number, number];
  const there = drawn.replaceAll('x="914400" y="1828800"', `x="${x}" y="${y}"`).replaceAll('cx="3657600" cy="1828800"', `cx="${w}" cy="${h}"`);
  const theirs = anew(rewritten(base, SLIDE(1), (xml) => xml.replace(frame, there).replace("What changes", "What stays")), 3);
  const both = await joined(base, theirs, base);
  expect(told(both.changes)).toEqual([expect.stringMatching(/^text .*What changes → .*What stays$/u)]);
  expect(partOf(both.file, SLIDE(1)).match(/<p:graphicFrame>|<p:grpSp>/gu)).toEqual(["<p:graphicFrame>"]);
});

test("a line written anew in another look has that look in all its words, those it had before among them", async () => {
  const box = (words: string, look: string): Uint8Array => deck([{ id: 256, shapes: title("Boat club") + shape({ id: 5, at: [1, 5, 3, 1], words: [para(run(words, look))] }) }]);
  for (const [was, is] of [["ここに名前", "ここに住所と電話"], ["Where this could go next for your club", "What comes next for this harbour"]] as const) {
    const [base, theirs] = [box(was, 'sz="1600"/>'), box(is, 'sz="2200" b="1"/>')];
    expect((await joined(base, theirs, base)).differs).toEqual([]);
  }
});

test("words typed in a plain shape, which had no text body, are told and come over, and go again", async () => {
  const bare = (xml: string): string => xml.replace(/(<p:cNvPr id="5".*?<\/p:spPr>)<p:txBody>.*?<\/p:txBody>/su, "$1");
  const [plain, typed] = [rewritten(club, SLIDE(1), bare), said(club, 1, "Ask at the gate", "Ring the bell")];
  expect(told(await changes(plain, typed))).toEqual([expect.stringMatching(/^text .* → .*: Ring the bell$/u)]);
  const both = await joined(plain, typed, said(plain, 1, "3%", "4%"));
  expect([both.clashes, both.differs.length, partOf(both.file, SLIDE(1)).includes("Ring the bell")]).toEqual([[], 1, true]);
  const back = await joined(typed, plain, both.file);
  expect(partOf(back.file, SLIDE(1))).toBe(partOf(said(plain, 1, "3%", "4%"), SLIDE(1)));
  // Each typed words of its own there: the caller's to decide.
  const [own, other] = [await joined(plain, typed, club), await joined(plain, typed, club, { prefer: "theirs" })];
  expect([own, other].map((r) => [r.clashes.map((c) => c.stands), /Ask at the gate|Ring the bell/u.exec(partOf(r.file, SLIDE(1)))?.[0]])).toEqual([[["now"], "Ask at the gate"], [["theirs"], "Ring the bell"]]);
});

test("a new box that has the number of one that went is a new box, and comes over with its words", async () => {
  const arrow = shape({ id: 6, name: "Arrow", at: [8, 1, 1, 1] }).replace('prst="rect"', 'prst="downArrow"').replace(/<p:txBody>.*?<\/p:txBody>/su, "");
  const slide = (more: string): Uint8Array => deck([{ id: 256, shapes: title("Boat club") + more }]);
  const [base, theirs] = [slide(arrow), slide(shape({ id: 6, name: "Note", at: [1, 5, 4, 1], words: ["Tides in May"] }))];
  const now = slide(arrow + shape({ id: 7, name: "Hint", at: [1, 3, 4, 1], words: ["Bring boots"] }));
  expect((await changes(base, theirs)).map((c) => c.kind).sort()).toEqual(["added", "removed"]);
  const both = partOf((await joined(base, theirs, now)).file, SLIDE(1));
  expect([both.includes("Tides in May"), both.includes("Bring boots"), both.includes("downArrow")]).toEqual([true, true, false]);
});

test("words that each hand changed in shapes of their own of one diagram stand both, and in one shape they are a clash with all three", async () => {
  const base = diagrammed();
  const worded = async (was: string, is: string): Promise<Uint8Array> => {
    const r = await read(base);
    const line = !r.ok || r.format !== "deck" ? undefined : r.lines.find((l) => l.words === was)?.line;
    const done = await change(base, [{ line: line ?? "", words: is }], BY);
    if (!done.ok) throw new Error(JSON.stringify(done.refused));
    return done.file;
  };
  const [tar, autumn, paint] = [await worded("Tar the hull", "Tar the deck"), await worded("Autumn", "Winter"), await worded("Tar the hull", "Paint the hull")];
  const both = await joined(base, tar, autumn);
  for (const part of ["/ppt/diagrams/data1.xml", "/ppt/diagrams/drawing1.xml"]) expect([...partOf(both.file, part).matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1])).toEqual(["Spring", "Tar the deck", "Winter"]);
  expect([both.clashes, (await joined(both.file, autumn, both.file)).differs, (await joined(base, tar, both.file)).changes]).toEqual([[], [], []]);
  // Beside other work of now, and new on a slide, a diagram has the drawing that viewers show.
  const wordsIn = (file: Uint8Array): string[][] => partNames(file).filter((n) => /\/diagrams\/(?:data|drawing)\d*\.xml$/u.test(n)).sort().map((n) => [...partOf(file, n).matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1] ?? ""));
  const renamed = rewritten(base, SLIDE(1), (xml) => xml.replace("What changes", "What stays"));
  expect(wordsIn((await joined(base, tar, renamed)).file)).toEqual([["Spring", "Tar the deck", "Autumn"], ["Spring", "Tar the deck", "Autumn"]]);
  expect(wordsIn((await joined(harbour(), base, rewritten(harbour(), SLIDE(1), (xml) => xml.replace("What changes", "What stays")))).file)).toEqual([["Spring", "Tar the hull", "Autumn"], ["Spring", "Tar the hull", "Autumn"]]);
  const one = await joined(base, tar, paint);
  expect(one.clashes.map((c) => [c.base, c.theirs, c.now, c.stands])).toEqual([["Spring · Tar the hull · Autumn", "Spring · Tar the deck · Autumn", "Spring · Paint the hull · Autumn", "now"]]);
});

test("words that somebody typed in a box of a group stand, with the group, where the other hand took the group out", async () => {
  const group = (words: string): string =>
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="Pair"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/><a:chOff x="914400" y="914400"/><a:chExt cx="3657600" cy="914400"/></a:xfrm></p:grpSpPr>${shape({ id: 21, at: [1, 1, 2, 1], words: [words] })}${shape({ id: 22, at: [3, 1, 2, 1], words: ["Bring boots"] })}</p:grpSp>`;
  const slide = (more: string): Uint8Array => deck([{ id: 256, shapes: title("Boat club") + more }]);
  for (const prefer of ["now", "theirs"] as const) {
    const both = await joined(slide(group("Tides in May")), slide(group("Tides in June")), slide(""), { prefer });
    expect(both.clashes.map((c) => [c.stands, c.theirs?.includes("Tides in June"), c.now])).toEqual([["theirs", true, null]]);
    expect([...partOf(both.file, SLIDE(1)).matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1])).toEqual(["Boat club", "Tides in June", "Bring boots"]);
  }
  const less = await joined(slide(group("Tides in May")), slide(group("Tides in June")), slide(group("Tides in May").replace(/<p:sp>.*?<\/p:sp>/su, "")));
  expect(partOf(less.file, SLIDE(1))).toMatch(/<p:grpSp>.*Tides in June.*<\/p:grpSp>/su);
});

test("a slide or a box that one hand put in twice and the other once stands there twice", async () => {
  const [first, second, third] = SLIDES as readonly [Slide, Slide, Slide];
  const copies = (...ids: readonly number[]): Uint8Array => deck([first, ...ids.map((id) => ({ ...first, id })), second, third]);
  expect(partNames((await joined(club, copies(300, 301), copies(300))).file).filter((n) => /\/slides\/slide\d+\.xml$/u.test(n))).toHaveLength(5);
  const notes = (...ids: readonly number[]): Uint8Array => deck([{ ...first, shapes: first.shapes + ids.map((id) => shape({ id, name: "Note", at: [8, 1, 2, 1], words: ["Tides"] })).join("") }, second, third]);
  const both = await joined(club, notes(30, 31), notes(30));
  expect(partOf(both.file, SLIDE(1)).match(/Tides/gu)).toHaveLength(2);
  expect((await joined(club, notes(30, 31), both.file)).changes).toEqual([]);
});

test("a table that would be left without a column keeps the last one, and says so, and one without words takes a row and a column of both", async () => {
  const fees = (rows: readonly (readonly string[])[]): Uint8Array => deck([{ id: 257, shapes: title("Fees") + table(4, rows) }]);
  const last = await joined(fees([["Red", "Green"]]), fees([["Green"]]), fees([["Red"]]));
  expect([last.clashes.map((c) => [c.kind, c.stands]), partOf(last.file, SLIDE(1)).match(/Red|Green/gu)]).toEqual([[["removed", "now"]], ["Red"]]);
  const blank = [["", ""], ["", ""]];
  const wide = fees([["", "Fee", ""], ["", "Days", ""], ["Gig", "", "120"]]);
  expect(told(await changes(fees(blank), wide))).toEqual(["added - → | Fee | Days |  |", "added - → | Gig |  | 120 |"]);
  const both = await joined(fees(blank), fees([["", ""], ["Yawl", "180"], ["", ""]]), wide);
  expect(partOf(both.file, SLIDE(1)).match(/Fee(?=<\/a:t>)|Days|Gig|120|Yawl|180/gu)?.sort()).toEqual(["120", "180", "Days", "Fee", "Gig", "Yawl"]);
});

test("a box, a group or a slide with a new comment on it stays where the other hand took it out, whoever is preferred", async () => {
  const base = harbour();
  const r = await read(base);
  if (!r.ok || r.format !== "deck") throw new Error("unread");
  const [box, slide] = [r.lines.find((l) => l.text.includes("Counted at"))?.line ?? "", r.facts.slides[2]?.line ?? ""];
  const edited = async (edit: DeckEdit): Promise<Uint8Array> => {
    const done = await change(base, [edit], BY);
    if (!done.ok) throw new Error(JSON.stringify(done.refused));
    return done.file;
  };
  for (const line of [box, slide]) {
    const [asked, gone] = [await edited({ comment: line, text: "Who counted?" }), await edited({ remove: line })];
    for (const [theirs, now] of [[asked, gone], [gone, asked]] as const)
      for (const prefer of ["now", "theirs"] as const) {
        const both = await joined(base, theirs, now, { prefer });
        const file = await read(both.file);
        if (!file.ok || file.format !== "deck") throw new Error("unread");
        expect(file.lines.filter((l) => (l.comments ?? []).length > 0).map((l) => [l.kind, l.comments?.map((c) => c.text)])).toEqual([[line === box ? "box" : "slide", ["Who counted?"]]]);
        expect(both.clashes.map((c) => [c.stands, c.comments])).toEqual([[now === gone ? "theirs" : "now", ["Who counted?"]]]);
        expect((await joined(base, theirs, both.file, { prefer })).changes).toEqual([]);
      }
  }
});

test("a box or a line that one hand carried to another slide stands in one place, whatever the other did to it or to the slides", async () => {
  const BOX = shape({ id: 20, at: [1, 4, 3, 1], words: ["Bring boots"] });
  type On = readonly [id: number, name: string, lines: readonly string[], more?: string];
  const slides = (...some: readonly On[]): Uint8Array => deck(some.map(([id, name, lines, more = ""]) => ({ id, shapes: title(name) + bullets(...lines) + more })));
  const [plan, end]: readonly [On, On] = [[256, "Plan", ["Costs are flat"]], [258, "End", ["Thank you"]]];
  const fees = (lines: readonly string[], more = ""): On => [257, "Fees", lines, more];
  const boxed = slides(plan, fees(["Open all year"], BOX), end);
  const toPlan = slides([256, "Plan", ["Costs are flat"], BOX], fees(["Open all year"]), end);
  const toEnd = slides(plan, fees(["Open all year"]), [258, "End", ["Thank you"], BOX]);
  const lined = slides(plan, fees(["Boats go out at ten", "Open all year"]), end);
  const lineToPlan = slides([256, "Plan", ["Costs are flat", "Boats go out at ten"]], fees(["Open all year"]), end);
  const lineToEnd = slides(plan, fees(["Open all year"]), [258, "End", ["Thank you", "Boats go out at ten"]]);
  const cases: readonly (readonly [base: Uint8Array, theirs: Uint8Array, now: Uint8Array, prefer: "now" | "theirs", words: string, on: string | null, clashes: number])[] = [
    [boxed, toPlan, toEnd, "now", "Bring boots", "End", 1],
    [boxed, toPlan, toEnd, "theirs", "Bring boots", "Plan", 1],
    [boxed, toPlan, slides(plan, fees(["Open all year"]), end), "now", "Bring boots", null, 1],
    [boxed, toPlan, slides(plan, end), "now", "Bring boots", "Plan", 0],
    [boxed, toEnd, slides(plan, fees(["Open all year"], BOX)), "now", "Bring boots", "Fees", 1],
    [boxed, slides(plan, fees(["Open all year"]), end), toPlan, "now", "Bring boots", "Plan", 1],
    [lined, lineToPlan, lineToEnd, "theirs", "Boats go out at ten", "End", 1],
    [lined, lineToPlan, slides(plan, fees(["Open all year"]), end), "now", "Boats go out at ten", null, 1],
  ];
  for (const [base, theirs, now, prefer, words, on, clashes] of cases) {
    const r = await joined(base, theirs, now, { prefer });
    const file = await read(r.file);
    if (!file.ok || file.format !== "deck") throw new Error("unread");
    const where = file.lines.filter((l) => l.words === words && (l.kind === "paragraph" || l.shape === 20)).map((l) => file.facts.slides[l.slide - 1]?.title);
    expect([where, r.clashes.length]).toEqual([on === null ? [] : [on], clashes]);
  }
  const both = await joined(boxed, toPlan, slides(plan, fees(["Open all year"], shape({ id: 20, at: [1, 4, 3, 1], words: ["Bring coats"] })), end), { prefer: "theirs" });
  expect([[...partOf(both.file, SLIDE(1)).matchAll(/Bring \w+/gu)].length, partOf(both.file, SLIDE(2)).includes("Bring coats"), both.clashes.every((c) => c.stands === "now")]).toEqual([0, true, true]);
});

test("a row that one hand put in has its words in a column that the other took out, whoever is preferred", async () => {
  const fees = (rows: readonly (readonly string[])[]): Uint8Array => deck([{ id: 257, shapes: title("Fees") + table(4, rows) }]);
  const [base, row, column] = [fees([["Boat", "Fee"], ["Gig", "120"]]), fees([["Boat", "Fee"], ["Gig", "120"], ["Raft", "20"]]), fees([["Boat"], ["Gig"]])];
  for (const [theirs, now, stands] of [[row, column, "theirs"], [column, row, "now"]] as const)
    for (const prefer of ["now", "theirs"] as const) {
      const both = await joined(base, theirs, now, { prefer });
      expect([both.clashes.map((c) => c.stands), [...partOf(both.file, SLIDE(1)).matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1]).slice(1)]).toEqual([[stands], ["Boat", "Fee", "Gig", "120", "Raft", "20"]]);
    }
});

test("an answer to a comment, or other words in it, keep the comment where the other hand took it out", async () => {
  const edited = async (file: Uint8Array, edit: DeckEdit, author = "Ann Teal"): Promise<Uint8Array> => {
    const done = await change(file, [edit], { author });
    if (!done.ok) throw new Error(JSON.stringify(done.refused));
    return done.file;
  };
  const threads = async (file: Uint8Array): Promise<unknown[]> => {
    const r = await read(file);
    return r.ok && r.format === "deck" ? r.lines.flatMap((l) => (l.comments ?? []).map((c) => [c.text, c.answers.map((a) => a.text)])) : [];
  };
  const first = await read(harbour());
  const line = first.ok && first.format === "deck" ? (first.facts.slides[1]?.line ?? "") : "";
  const base = await edited(harbour(), { comment: line, text: "Are these right?" });
  const r = await read(base);
  const id = r.ok && r.format === "deck" ? (r.lines.flatMap((l) => l.comments ?? [])[0]?.id ?? "") : "";
  const [answered, gone] = [await edited(base, { answer: id, text: "Yes, since May" }, "Bo Reed"), await edited(base, { uncomment: id })];
  for (const [theirs, now, stands] of [[answered, gone, "theirs"], [gone, answered, "now"]] as const)
    for (const prefer of ["now", "theirs"] as const) {
      const both = await joined(base, theirs, now, { prefer });
      expect([await threads(both.file), both.clashes.map((c) => [c.stands, c.comments])]).toEqual([[["Are these right?", ["Yes, since May"]]], [[stands, ["Yes, since May"]]]]);
      expect((await joined(base, theirs, both.file, { prefer })).changes).toEqual([]);
    }
});

test("`moved` goes from the file somebody has to the one given back, in every call, and names what is gone though a new box has its number", async () => {
  const [first, second, third] = SLIDES as readonly [Slide, Slide, Slide];
  const [gone, fresh] = [shape({ id: 9, name: "Note", at: [8, 1, 3, 1], words: ["Ask Ann"] }), shape({ id: 9, name: "Hint", at: [1, 6, 5, 1], words: ["Bring boots and ropes"] })];
  const [base, other] = [deck([first, { ...second, shapes: second.shapes + gone }, third]), deck([first, { ...second, shapes: second.shapes + fresh }])];
  const went = [{ slideId: 258, shape: null, to: null }, { slideId: 257, shape: 9, to: null }];
  const seen = await compare(base, other);
  expect(seen.ok && seen.format === "deck" && seen.moved).toEqual(went);
  // Theirs took them out; its new box stands in the file under a number that now had for nothing yet.
  const taken = await joined(base, other, base);
  expect([taken.moved, taken.movedFromTheirs]).toEqual([went, [{ slideId: 257, shape: 9, to: { slideId: 257, shape: 10 } }]]);
  const kept = await joined(base, base, other);
  expect([kept.moved, kept.movedFromTheirs]).toEqual([[], went]);
  // A box carried to another slide is there, by the number it has on it.
  const carried = await compare(base, deck([{ ...first, shapes: first.shapes + gone.replace('id="9"', 'id="12"') }, second, third]));
  expect(carried.ok && carried.format === "deck" && carried.moved).toEqual([{ slideId: 257, shape: 9, to: { slideId: 256, shape: 12 } }]);
  const r = await read(base);
  const line = r.ok && r.format === "deck" ? (r.lines.find((l) => l.text.includes("Ask Ann"))?.line ?? "") : "";
  const done = await change(base, [{ remove: line }], BY);
  expect(done.ok && done.format === "deck" && done.moved).toEqual([{ slideId: 257, shape: 9, to: null }]);
});

test("where both hands copied one slide and each wrote in its copy, a note on theirs goes to theirs and one on now's stays", async () => {
  const [first, second, third] = SLIDES as readonly [Slide, Slide, Slide];
  const copy = (words: string): Uint8Array => deck([first, { ...first, id: 259, shapes: first.shapes.replace("Ask at the gate", words) }, second, third]);
  const both = await joined(club, copy("Ask at the pier"), copy("Ask at the loft"));
  expect([both.moved, both.movedFromTheirs]).toEqual([[], [{ slideId: 259, shape: null, to: { slideId: 260, shape: null } }]]);
  const r = await read(both.file);
  const on = (slideId: number): unknown => (r.ok && r.format === "deck" ? r.lines.find((l) => l.slideId === slideId && l.shape === 5)?.words : null);
  expect([on(259), on(260)]).toEqual(["Ask at the loft", "Ask at the pier"]);
});
