// A chart, a picture or a table that a deck keeps from its reader on purpose: ao check does not call it gone where a box
// that says so stands in its place, and does where the slide only says so of something else.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const PLACE = box(1, 2.6, 7, 4);
const CHART: GPiece = { kind: "chart", name: "Offers", box: PLACE, chart: 0, alt: "What each yard asks" };
const TABLE: GPiece = { kind: "table", name: "Offers", box: PLACE, rows: [["Yard", "Asks"], ["North", "£41,200"], ["South", "£38,900"]] };
const SAYS = "Three yards sent an offer";
/** A slide with a line of words, and under it what `piece` is. */
const deck = (piece: GPiece, says = SAYS): string =>
  written("Offers.pptx", smallDeck("Offers", [{ layout: "Title Only", pieces: [titleOf("What the yards ask"), boxOf("Says", 1.6, says), piece] }], [], [{ title: "", categories: ["North", "South"], series: [{ name: "Asks", values: [41200, 38900] }] }]));
const note = (text: string): GPiece => ({ ...boxOf("Note", 2.6, text), box: PLACE });

async function said(now: string, was: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", was], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- ") && l.includes(" gone"));
}

it.each([["chart", CHART], ["table", TABLE]])("says nothing of a %s with a box in its place that says it is withheld", async (_, piece) => {
  expect(await said(deck(note("[What each yard asks: withheld, section 43(2)]")), deck(piece))).toEqual([]);
  expect(await said(deck(note("REDACTED")), deck(piece))).toEqual([]);
});

it.each([["chart", CHART], ["table", TABLE]])("names a %s that went where the box in its place says something else, or another line of the slide says that a name is withheld", async (kind, piece) => {
  const gone = [expect.stringMatching(new RegExp(`^- slide 1 "What the yards ask": the ${kind} .* is gone\\.$`, "u"))];
  expect(await said(deck(note("Both offers stand until May")), deck(piece))).toEqual(gone);
  expect(await said(deck(note("Both offers stand until May"), "Three yards sent an offer, one name withheld"), deck(piece, "Three yards sent an offer, one name withheld"))).toEqual(gone);
});
