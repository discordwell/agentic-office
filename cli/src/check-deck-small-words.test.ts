// ao check on a table or a text set much smaller than the deck sets the same elsewhere, with empty room under it.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const table = (name: string, ...rows: string[][]): GPiece => ({ kind: "table", name, box: box(1, 2, 11, 0.4 * rows.length), rows });
const slide = (title: string, ...pieces: GPiece[]): GSlide => ({ layout: "Title Only", pieces: [titleOf(title), ...pieces] });
const FARES = slide("Fares", table("Fares table", ["Ticket", "Price"], ["Adult", "4.00"], ["Child", "free"]));
const BOATS = slide("Boats", table("Boats table", ["Boat", "Seats"], ["Curlew", "40"], ["Dunlin", "60"]));
const PIERS = [["Pier", "Berths", "Lit"], ["North", "4", "yes"], ["South", "9", "no"], ["East", "2", "no"]];
/** The deck of these slides with the words of its last `n` slides' tables in `pt`. */
const shrunk = (pt: number, slides: GSlide[], n: number): Uint8Array =>
  partsRewritten(smallDeck("Ferry", slides), (d) => d.slides.slice(-n).map((s) => s.part), (x) =>
    x.replace(/<a:rPr lang="en-US" dirty="0"\/>(?=<a:t>[^<]*<\/a:t><\/a:r><a:endParaRPr[^>]*><\/a:p><\/a:txBody><a:tcPr)/gu, `<a:rPr lang="en-US" sz="${pt * 100}" dirty="0"/>`),
  );
const deck = (pt: number, ...last: GPiece[]): Uint8Array => shrunk(pt, [FARES, BOATS, slide("Piers", ...last)], 1);
const LINE = '- slide 3: the table "Pier | Berths | Lit" is in 11 pt, where the deck\'s other tables have 18 pt, and';

describe("ao check on small words beside empty room", () => {
  it("names a table far smaller than the deck's others, with the size that fits", async () => {
    const small = deck(11, table("Piers table", ...PIERS));
    expect(await checkLines(small)).toEqual([expect.stringMatching(/in under it stand empty\. Set its words at 18 pt, which fits there\.$/u)]);
    expect((await checkLines(small))[0]).toContain(LINE);
    expect(await checkLines(small, deck(18, table("Piers table", ...PIERS)))).toEqual([expect.stringContaining(LINE)]);
  });

  it("names a table of 14 pt that a change put beside tables that all have 18 pt, and not where theirs differ", async () => {
    const was = smallDeck("Ferry", [FARES, BOATS]);
    const now = deck(14, table("Piers table", ...PIERS));
    expect(await checkLines(now, was)).toEqual([expect.stringMatching(/^- slide 3: the table "Pier \| Berths \| Lit" is in 14 pt, where the deck's other tables have 18 pt, and .* Set its words at 18 pt, which fits there\.$/u)]);
    expect(await checkLines(now)).toEqual([]);
    const differ = (d: Uint8Array): Uint8Array => partsRewritten(d, (x) => x.slides.slice(0, 1).map((s) => s.part), (x) => x.replace(/<a:rPr lang="en-US" dirty="0"\/>(?=<a:t>(?:Adult|Child|4\.00|free|Ticket|Price)<)/gu, '<a:rPr lang="en-US" sz="2000" dirty="0"/>'));
    expect(await checkLines(differ(now), differ(was))).toEqual([]);
  });

  it("names two tables that one change made small, neither of them a measure for the other", async () => {
    const [piers, crew] = [slide("Piers", table("Piers table", ...PIERS)), slide("Crew", table("Crew table", ["Crew", "Boat"], ["Mate", "Curlew"]))];
    const all = [FARES, BOATS, piers, crew];
    expect(await checkLines(shrunk(11, all, 2), smallDeck("Ferry", all))).toEqual([
      expect.stringMatching(/^- slide 3: the table "Pier \| Berths \| Lit" is in 11 pt, where the deck's own tables have 18 pt, and .* Set its words at 18 pt, which fits there\. 1 more like it: slide 4\.$/u),
    ]);
    expect(await checkLines(shrunk(11, all, 2), shrunk(11, all, 2))).toEqual([]);
  });

  it("says where a note under it goes", async () => {
    const note = boxOf("Note", 3.7, "Counted in May", { size: 12 });
    expect(await checkLines(deck(11, table("Piers table", ...PIERS), note))).toEqual([expect.stringMatching(/Set its words at 18 pt and move what stands under it down to y 3\.\d\d in, which fits there\.$/u)]);
  });

  it("says nothing where the slide stood so, where no room is left, or where the words are only a little smaller", async () => {
    const small = deck(11, table("Piers table", ...PIERS));
    expect(await checkLines(small, small)).toEqual([]);
    expect(await checkLines(deck(11, table("Piers table", ...PIERS, ["West", "3", "yes"])), small)).toEqual([]);
    const full = Array.from({ length: 10 }, (_, i) => [`Pier ${i + 1}`, "4", "yes"]);
    expect(await checkLines(deck(11, table("Piers table", ["Pier", "Berths", "Lit"], ...full)))).toEqual([]);
    expect(await checkLines(deck(15, table("Piers table", ...PIERS)))).toEqual([]);
  });

  it("names a text that a change made small, and none that was small from the start", async () => {
    const lines = "The ferry leaves the north pier at seven sharp on every working day, and it is back before the school bus comes down the hill to the harbour road";
    const text = (title: string, size: number): GSlide => slide(title, { ...boxOf("Text", 2, lines, { size }), box: box(1, 2, 11, 1.2) });
    const ferry = (size: number): Uint8Array => smallDeck("Ferry", [text("Morning", 20), text("Noon", 20), text("Night", size)]);
    expect(await checkLines(ferry(11), ferry(20))).toEqual([
      expect.stringMatching(/^- slide 3: the text "The ferry leaves the north pier at seven…" is in 11 pt, where the deck's other texts have 20 pt, and [\d.]+ in under it stand empty\. Set its words at 20 pt, which fits there\.$/u),
    ]);
    expect(await checkLines(ferry(11))).toEqual([]);
  });

  it("says nothing of a new slide's note, by its sign or by the size the deck's own notes have", async () => {
    const words = "The ferry leaves the north pier at seven sharp on every working day, and it is back before the school bus comes down the hill";
    const text = (title: string, say: string, size: number, ...more: GPiece[]): GSlide => slide(title, { ...boxOf("Text", 2, say, { size }), box: box(1, 2, 11, 1.2) }, ...more);
    const was = [text("Morning", words, 20), text("Noon", words, 20)];
    const now = (say: string, size: number, ...more: GPiece[]): Promise<string[]> => checkLines(smallDeck("Ferry", [...was, text("Night", say, size, ...more)]), smallDeck("Ferry", was));
    expect(await now(`${words} again`, 12)).toHaveLength(1);
    for (const sign of ["† ", "* ", "² ", "Note: ", "NB: "]) expect(await now(`${sign}${words} again`, 12)).toEqual([]);
    const note = boxOf("Note", 5, "Times as printed on the board at the north pier", { size: 12 });
    const noted = [...was.slice(0, 1), text("Noon", words, 20, note)];
    const beside = (size: number): Promise<string[]> => checkLines(smallDeck("Ferry", [...noted, text("Night", `${words} again`, size)]), smallDeck("Ferry", noted));
    expect(await beside(12)).toEqual([]);
    expect(await beside(10)).toHaveLength(1);
  });

  it("says nothing of a small text close under a new table, and names it where it stands far from it", async () => {
    const words = "The ferry leaves the north pier at seven sharp on every working day, and it is back before the school bus comes down the hill";
    const at = (title: string, y: number, size: number, ...more: GPiece[]): GSlide => slide(title, { ...boxOf("Text", y, words, { size }), box: box(1, y, 11, 0.7) }, ...more);
    const was = [at("Morning", 2, 20), at("Noon", 2, 20)];
    const now = (y: number): Promise<string[]> => checkLines(smallDeck("Ferry", [...was, at("Night", y, 12, table("Piers table", ...PIERS))]), smallDeck("Ferry", was));
    expect(await now(3.7)).toEqual([]);
    expect(await now(5)).toEqual([expect.stringContaining(`the text "The ferry leaves the north pier at seven…" is in 12 pt`)]);
  });
});
