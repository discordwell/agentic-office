// Lines put into a list of a slide and rows put into a table by a script that writes their words alone: ao check names
// those that show in the layout's own look where the lines beside them have another, and no line that was given a look.
import { afterEach, expect, it } from "vitest";
import { box, type GPiece, type GRun } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

type Look = Omit<GRun, "text">;
type Line = readonly [text: string, look: Look];
const SMALL: Look = { size: 12, font: "Georgia" };
const HEAD: Look = { size: 20, bold: true };

const deck = (...pieces: readonly GPiece[]): Uint8Array => smallDeck("Jetty", [{ layout: "Title Only", pieces: [titleOf("What the jetty needs"), ...pieces] }]);
const list = (...lines: readonly Line[]): Uint8Array =>
  deck({ kind: "shape", name: "Needs", textBox: true, box: box(1, 2, 7, 3), body: { paras: lines.map(([text, look]) => ({ runs: [{ text, ...look }] })) } });
type Row = readonly [cells: readonly string[], small: boolean];
/** A table with a word at 12 pt in Georgia in each cell of a small row, and with no look of its own in the others'. */
const table = (...rows: readonly Row[]): Uint8Array =>
  partsRewritten(
    deck({ kind: "table", name: "Boats", box: box(1, 2, 7, 0.4 * rows.length), rows: rows.map(([cells]) => cells) }),
    (d) => d.slides.map((s) => s.part),
    (xml) => {
      let row = 0;
      return xml.replace(/<a:tr [\s\S]*?<\/a:tr>/gu, (tr) => (rows[row++]?.[1] === true ? tr.replaceAll('<a:rPr lang="en-US" dirty="0"/>', '<a:rPr lang="en-US" sz="1200" dirty="0"><a:latin typeface="Georgia"/></a:rPr>') : tr));
    },
  );

async function said(now: Uint8Array, was: Uint8Array): Promise<string[]> {
  const { text } = await runAo(["check", written("Jetty.pptx", now), "--against", written("Jetty, before.pptx", was)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const ROPE: Line = ["Two new ropes", SMALL];
const LAMP: Line = ["A lamp at the far end", SMALL];

it("names a line put into a list without the look of the lines beside it", async () => {
  const was = list(ROPE, LAMP);
  expect(await said(list(ROPE, ["A second ladder", {}], LAMP), was)).toEqual([
    '- slide 1 "What the jetty needs": the new line "A second ladder" shows in Calibri 18 in #1B1F2A, where the lines beside it show in Georgia 12 in #1B1F2A. Give it that look: write the words into the runs of a copied line, not over its whole text.',
  ]);
  expect(await said(list(["For the boats", HEAD], ROPE, LAMP, ["A second ladder", {}], ["Paint", {}]), list(["For the boats", HEAD], ROPE, LAMP))).toEqual([
    expect.stringMatching(/^- slide 1 "What the jetty needs": the new lines "A second ladder" and "Paint" show in Calibri 18 .*, where the lines beside them show in Georgia 12 /u),
  ]);
});

it("says nothing of a new line that has their look or was given one, or of a list whose lines have none or several", async () => {
  expect(await said(list(ROPE, LAMP, ["A second ladder", SMALL]), list(ROPE, LAMP))).toEqual([]);
  expect(await said(list(ROPE, LAMP, ["All before May", { size: 16 }]), list(ROPE, LAMP))).toEqual([]);
  expect(await said(list(ROPE, ["A second ladder", {}]), list(ROPE))).toEqual([]);
  expect(await said(list(ROPE, ["A lamp", {}], ["A second ladder", {}]), list(ROPE, ["A lamp", {}]))).toEqual([]);
});

const BOATS: readonly Row[] = [[["Boat", "Berth"], false], [["Heron", "North"], true], [["Plover", "South"], true]];
it("names a row put into a table without the look of the rows beside it, and not a new heading", async () => {
  expect(await said(table(...BOATS, [["Teal", "West"], false]), table(...BOATS))).toEqual([
    '- slide 1 "What the jetty needs": the new row "Teal | West" shows in Calibri 18 in #1B1F2A, where the rows beside it show in Georgia 12 in #1B1F2A. Give it that look: write the words into the runs of a copied row, not over its whole text.',
  ]);
  expect(await said(table(...BOATS, [["Teal", "West"], true]), table(...BOATS))).toEqual([]);
  expect(await said(table([["All boats", "In May"], false], ...BOATS.slice(1)), table(...BOATS.slice(1)))).toEqual([]);
});

it("takes lines that a few bold words lead for plain ones", async () => {
  const led = (...lines: readonly (readonly [lead: string, rest: string])[]): Uint8Array =>
    deck({ kind: "shape", name: "Needs", textBox: true, box: box(1, 2, 7, 3), body: { paras: lines.map(([lead, rest]) => ({ runs: [...(lead === "" ? [] : [{ text: lead, bold: true }]), { text: rest }] })) } });
  const rows = [["Rowers: ", "two new ropes"], ["Guests: ", "a lamp at the far end"]] as const;
  expect(await said(led(["", "The jetty has to have:"], ...rows), led(...rows))).toEqual([]);
  expect(await said(led(["", "The jetty has to have:"], ["Rowers and guests", ""], ["Swimmers", ""]), led(["Rowers and guests", ""], ["Swimmers", ""]))).toEqual([expect.stringContaining('"The jetty has to have:" shows in Calibri 18 in')]);
});
