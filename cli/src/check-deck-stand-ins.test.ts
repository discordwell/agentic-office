// ao check on words typed on a slide to hold the place of others, and left.
import { afterEach, describe, expect, it } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { checkLines } from "./testing/check-lines.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const slide = (title: string, ...pieces: GPiece[]): GSlide => ({ layout: "Title Only", pieces: [titleOf(title), ...pieces] });
const text = (title: string, ...lines: string[]): GSlide => ({ layout: "Title and Content", pieces: [titleOf(title), contentOf(lines)] });
const table = (rows: string[][]): GSlide => slide("Stores", { kind: "table", name: "Stores table", box: box(1, 2, 11, 0.4 * rows.length), rows });
const deck = (...slides: GSlide[]): Uint8Array => smallDeck("Ferry", slides);
const FARES = text("Fares", "Adults pay 4.00 and children go free");
const FIX = "Write those that the request or the file gives, make none up, leave the rest as they stand, and name them in your reply.";

describe("ao check on words that hold the place of others", () => {
  it("names a program's prompt written as text, with an old deck and without", async () => {
    const now = deck(FARES, text("Piers", "Click to add text"), slide("Crew", boxOf("Name", 3, "Your title here")));
    const line = `- slides 2 and 3: "Click to add text" and "Your title here" still stand there for the real words. ${FIX}`;
    expect(await checkLines(now)).toEqual([line]);
    expect(await checkLines(now, deck(FARES, text("Piers", "North and south"), slide("Crew", boxOf("Name", 3, "Six on each boat"))))).toContain(line);
    expect(await checkLines(now, now)).toEqual([]);
    expect(await checkLines(deck(FARES, text("Brygger", "Klikk for å legge til tekst")))).toEqual([`- slide 2: "Klikk for å legge til tekst" still stands there for the real words. ${FIX}`]);
  });

  it("names a table's cell that asks for its figure beside cells filled in", async () => {
    const line = `- slide 1: "Enter minimum" still stands there for the real words. ${FIX}`;
    const now = deck(table([["Item", "Fewest"], ["Rope", "Enter minimum"], ["Paint", "40"], ["Oil", "12"]]));
    expect(await checkLines(now)).toEqual([line]);
    const asked = deck(table([["Item", "Fewest"], ["Rope", "Enter minimum"], ["Paint", "Enter minimum"], ["Oil", "Enter minimum"]]));
    expect(await checkLines(now, asked)).toEqual([line]);
    expect(await checkLines(asked)).toEqual([]);
    expect(await checkLines(deck(table([["Item", "Owner"], ["Rope", "Enter owner"], ["Paint", "The master"]])))).toEqual([line.replace("minimum", "owner")]);
  });

  it("says nothing of a table that tells how a form is filled in", async () => {
    const how = (last: string): Uint8Array => deck(table([["Field", "What to do"], ["Name", "Enter your name"], ["Day", "Choose a day"], ["Boat", last]]));
    expect(await checkLines(how("Tick the boat"))).toEqual([]);
    expect(await checkLines(how("Heron"))).toEqual([expect.stringContaining('"Enter your name" still stands there')]);
  });

  it("names bracketed and filler words of a deck alone", async () => {
    expect(await checkLines(deck(FARES, text("Crew", "[Name] is the master", "Lorem ipsum dolor sit amet")))).toEqual([`- slide 2: "[Name]" and "Lorem ipsum" still stand there for the real words. ${FIX}`]);
  });

  it("says nothing of steps that tell what to do, of what is openly not known, or of a form", async () => {
    expect(await checkLines(deck(text("Booking", "Click the boat you want", "Enter the order", "Click to add a passenger", "Click the picture to see the film"), slide("Crew", boxOf("Master", 3, "Master: TBC"))))).toEqual([]);
    expect(await checkLines(deck(table([["Step", "What to do"], ["1", "Enter the order"], ["2", "Type your name"], ["3", "Check the boat"]])))).toEqual([]);
    expect(await checkLines(deck(...["A", "B", "C", "D", "E", "F"].map((t) => text(`Boat ${t}`, "Click to add text"))))).toEqual([]);
  });
});
