// What compare says of two decks: each thing a hand changed once, by itself and where it stands in both files, the same
// whichever file is the older, and nothing of what another program only spells its own way.
import { expect, test } from "vitest";
import { compare } from "../index.ts";
import { anew, bullets, deck, image, para, picture, rewritten, run, shape, table, title, type Slide } from "../testing/decks.ts";
import type { DeckCompared } from "../deck/types.ts";

async function compared(old: Uint8Array, now: Uint8Array): Promise<DeckCompared> {
  const r = await compare(old, now);
  if (!r.ok || r.format !== "deck") throw new Error(JSON.stringify(r));
  return r;
}
/** Each change in a few words: its kind, its slide in both files, and what it says. */
const told = ({ changes }: DeckCompared): string[] => changes.map((c) => `${c.kind} ${c.oldSlide ?? "-"}>${c.slide ?? "-"} ${c.what ?? `${c.was ?? "-"} → ${c.now ?? "-"}`}`);

const NOTE = shape({ id: 5, at: [1, 5, 3, 1], words: ["Ask at the gate"] });
const CLUB: readonly Slide[] = [
  { id: 256, shapes: title("Boat club") + bullets("Fees rise by 3%", "The slip stays free") + NOTE },
  { id: 257, shapes: title("Fees") + table(4, [["Boat", "Fee"], ["Gig", "120"], ["Skiff", "80"]]) },
  { id: 258, shapes: title("Berths") + picture(6, "rId7", [1, 2, 3, 2]), media: { rId7: image(1) } },
];
const club = deck(CLUB);
/** The club's deck with a slide's text rewritten. */
const with_ = (slide: number, was: string, now: string): Uint8Array => rewritten(club, `/ppt/slides/slide${slide}.xml`, (xml) => xml.replace(was, now));

test("words, a place and a look on one line are three changes, each with the line in both files", async () => {
  const now = deck([{ ...(CLUB[0] as Slide), shapes: title("Boat club") + bullets("Fees rise by 3%", "The slip stays free") + shape({ id: 5, at: [2, 5, 3, 1], words: [para(run("Ask at the pier", 'b="1"/>'))] }) }, ...CLUB.slice(1)]);
  const r = await compared(club, now);
  expect(told(r)).toEqual([
    "place 1>1 x 1.00 → x 2.00",
    "text 1>1 rectangle · x 1.00 y 5.00 w 3.00 h 1.00 · anchored top: Ask at the gate → rectangle · x 2.00 y 5.00 w 3.00 h 1.00 · anchored top: **Ask at the pier**",
    "format 1>1 bold",
  ]);
  expect(r.changes.every((c) => c.slideId === 256 && c.shape === 5 && c.oldShape === 5 && c.part === "slide" && c.line !== null)).toBe(true);
});

test("a slide that moved, one that is hidden, one put in and one taken out are a change each", async () => {
  const [first, second, third] = CLUB as readonly [Slide, Slide, Slide];
  expect(told(await compared(club, deck([third, first, second])))).toEqual(["moved 3>1 slide 3 → slide 1"]);
  expect(told(await compared(club, deck([{ ...first, attrs: 'show="0"' }, second, third])))).toEqual(["format 1>1 hidden"]);
  const more = await compared(club, deck([first, { id: 300, shapes: title("Tides") + bullets("High at noon", "Low at six") }, second, third]));
  expect(more.changes.map((c) => [c.kind, c.slide, c.slideId, c.after, c.was, c.now?.split("\n").at(-1)])).toEqual([["added", 2, 300, more.changes[0]?.after, null, "  • Low at six"]]);
  expect(told(await compared(club, deck([first, third])))).toHaveLength(1);
});

test("a cell, a row and a column of a table", async () => {
  const fees = (rows: readonly (readonly string[])[]): Uint8Array => deck([CLUB[0] as Slide, { id: 257, shapes: title("Fees") + table(4, rows) }, CLUB[2] as Slide]);
  const cell = await compared(club, fees([["Boat", "Fee"], ["Gig", "125"], ["Skiff", "80"]]));
  expect(cell.changes.map((c) => [c.kind, c.was, c.now, typeof c.cell])).toEqual([["text", "120", "125", "string"]]);
  expect(told(await compared(club, fees([["Boat", "Fee"], ["Gig", "120"], ["Punt", "60"], ["Skiff", "80"]])))).toEqual(["added ->2 - → | Punt | 60 |"]);
  const wide = fees([["Boat", "Berth", "Fee", "Crew"], ["Gig", "A4", "120", "4"], ["Skiff", "B2", "80", "2"], ["Yawl", "C1", "180", "6"]]);
  expect(told(await compared(wide, fees([["Berth", "Fee", "Boat", "Crew"], ["A4", "120", "Gig", "4"], ["B2", "85", "Skiff", "2"], ["C1", "180", "Yawl", "6"], ["D3", "60", "Punt", "1"]]))).sort()).toEqual(["added ->2 - → | D3 | 60 | Punt | 1 |", "moved 2>2 | Boat | Gig | Skiff | Yawl | → | Boat | Gig | Skiff | Yawl | Punt |", "text 2>2 80 → 85"]);
  expect(told(await compared(club, fees([["Boat", "Berth", "Fee"], ["Gig", "A4", "120"], ["Skiff", "B2", "80"]])))).toContain("added ->2 - → | Berth | A4 | B2 |");
});

test("another picture in a frame, and what it says to those who hear the slides", async () => {
  const other = deck([...CLUB.slice(0, 2), { id: 258, shapes: title("Berths") + picture(6, "rId7", [1, 2, 3, 2], "Two boats"), media: { rId7: image(2) } }]);
  expect(told(await compared(club, other))).toEqual(["text 3>3 alt: A boat at its berth → alt: Two boats", "format 3>3 another picture"]);
});

test("a change has one id whichever file is called the older, and equal changes have their own", async () => {
  const now = rewritten(with_(1, "3%", "4%"), "/ppt/slides/slide2.xml", (xml) => xml.replace(">120<", ">9<").replace(">80<", ">9<"));
  const [there, back] = [await compared(club, now), await compared(now, club)];
  const ids = there.changes.map((c) => c.id);
  expect(new Set(ids).size).toBe(3);
  expect(back.changes.map((c) => c.id)).toEqual(ids);
  expect(back.changes.map((c) => [c.was, c.now])).toEqual(there.changes.map((c) => [c.now, c.was]));
});

test("what another program spells its own way is no change, and one hand's edit in its file is", async () => {
  const theirs = anew(club, 3);
  expect(told(await compared(club, theirs))).toEqual([]);
  const edited = rewritten(theirs, "/ppt/slides/slide1.xml", (xml) => xml.replace("slip stays", "slip is").replace(" stays", " is"));
  expect(told(await compared(club, edited))).toEqual(["text 1>1 • The slip stays free → • The slip is free"]);
});

const FADES = '<p:transition><p:fade/></p:transition>';
test("a movement that a program lost is named in a note, and one that a hand took out is a change", async () => {
  const moving = deck(CLUB.map((s) => ({ ...s, after: FADES })));
  const lost = await compared(moving, anew(club, 3));
  expect([told(lost), lost.notes.map((n) => n.code)]).toEqual([[], ["lost_by_program"]]);
  expect(told(await compared(moving, deck(CLUB.map((s, k) => (k === 1 ? s : { ...s, after: FADES })))))).toEqual(["format 2>2 how it comes in"]);
});

test("a file that is no deck, and one that no program opens, are named by what the caller calls them", async () => {
  const r = await compare(club, new Uint8Array([1, 2, 3]));
  expect(r.ok ? null : r.refused[0]?.code).toBe("file_unreadable");
});

test("a box that its style fills and a hand fills in a colour near to it is another look, and one in the same colour is none", async () => {
  const styled = (fill: string): Uint8Array =>
    deck([{ id: 256, shapes: shape({ id: 5, at: [1, 5, 3, 1], words: ["Ask at the gate"] }).replace("</p:spPr>", `${fill}</p:spPr><p:style><a:lnRef idx="0"><a:schemeClr val="accent6"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent6"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent6"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>`) }]);
  const filled = (colour: string): string => `<a:solidFill>${colour}</a:solidFill>`;
  expect(told(await compared(styled(""), styled(filled('<a:schemeClr val="accent6"/>'))))).toEqual([]);
  expect(told(await compared(styled(""), styled(filled('<a:schemeClr val="accent6"><a:lumMod val="75000"/></a:schemeClr>'))))).toEqual([expect.stringMatching(/^format 1>1 fill #\w{6} → #\w{6}$/u)]);
});

test("a line that moved is told as moved, also where a new one stands in its old place", async () => {
  const [first, ...rest] = CLUB as readonly [Slide, ...Slide[]];
  const now = deck([{ ...first, shapes: title("Boat club") + bullets("Ask Ann", "The slip stays free", "Fees rise by 3%") + NOTE }, ...rest]);
  expect(told(await compared(club, now)).sort()).toEqual(["added ->1 - → • Ask Ann", "moved 1>1 • Fees rise by 3% → • Fees rise by 3%"]);
});
