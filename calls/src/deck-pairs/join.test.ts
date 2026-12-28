// What join makes of two versions of a deck: both hands' work stands, the same words are the caller's to decide, one
// change can be taken back, and nothing is written that nobody changed.
import { expect, test } from "vitest";
import { compare, join, type JoinOptions } from "../index.ts";
import { anew, bullets, deck, image, partNames, partOf, picture, rewritten, shape, table, title, type Slide } from "../testing/decks.ts";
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
  const none = await joined(after, club, later, { only: ["none"] });
  expect([none.changes, none.notes.map((n) => n.code)]).toEqual([[], ["change_unknown"]]);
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

test("a box that one hand took out and the other wrote in is told, and stays out unless theirs is preferred", async () => {
  const theirs = said(club, 1, "Ask at the gate", "Ask at the pier");
  const now = deck([{ id: 256, shapes: title("Boat club") + bullets("Fees rise by 3% for all of the boats", "The slip stays free", "Keys hang in the shed") }, ...SLIDES.slice(1)]);
  const [own, other] = [await joined(club, theirs, now), await joined(club, theirs, now, { prefer: "theirs" })];
  expect(own.clashes.map((c) => [c.now, c.stands])).toEqual([[null, "now"]]);
  expect(partOf(own.file, SLIDE(1))).not.toContain("Ask at");
  expect(partOf(other.file, SLIDE(1))).toContain("Ask at the pier");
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
