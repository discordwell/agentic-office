// Each kind of edit saved with changes tracked: accepted, the file is as the same edit made directly leaves it, and
// rejected, as it was.
import { expect, it } from "vitest";
import { decided } from "../testing/calls.ts";
import { HEADING } from "../testing/word.ts";
import { cell, file, grid, itemOf, lines, p, saved, under, written } from "../testing/word-folder.ts";

const text = file(p("Words here."), p("One", itemOf(2)), p("Two", itemOf(2)), grid("", cell("Oak") + cell("1"), cell("Ash") + cell("2")), p("Rates", HEADING), p("Plain words stand here."), p("End."));
const less = (words: RegExp) => (all: string[]): string[] => all.filter((l) => !words.test(l));
const table = (line: (l: string) => string, row: (l: string) => string) => (all: string[]): string[] => all.map((l) => (l.includes("⟦table") ? line(l) : /^\{\w+\} \|/u.test(l) ? row(l) : l));

const EDITS: readonly (readonly [string, (all: string[]) => string[]])[] = [
  ["words", written(["Words here", "Words there"])],
  ["a line's look", written([/\} Plain/u, "} [centered · bold] Plain"])],
  ["a line's style, given", written([/\} Plain/u, "} ## Plain"])],
  ["a line's style, taken off", written(["# Rates", "Rates"])],
  ["a new line", under("Plain", "New line.")],
  ["a new last line", under("End.", "Last.")],
  ["a line taken out", less(/Plain words/u)],
  ["a line moved", ([first = "", ...rest]) => under("Plain", first)(rest)],
  ["a line cut in two", (all) => all.flatMap((l) => (l.includes("Plain") ? [l.replace(" stand here.", ""), "stand here."] : [l]))],
  ["an item put in", under("One", "- New")],
  ["an item taken out", less(/Two/u)],
  ["new lists of two levels and kinds", under("Plain", "- a", "  - b", "Between.", "1. c", "2. d")],
  ["a row put in", under("Oak", "| Elm | 3 |")],
  ["a row taken out", less(/\| Oak/u)],
  ["a cell's words and a new paragraph in it", written(["| Oak |", "| Oak tree ¶ More |"])],
  ["a cell's fill", written(["| Oak |", "| [shaded D9E2F3] Oak |"])],
  ["a row's height", written(["| Oak", "[height 20 mm] | Oak"])],
  ["a column put in", table((l) => l.replace("150 pt, 150 pt", "150 pt, 150 pt, 100 pt").replace("2 columns", "3 columns"), (l) => `${l} x |`)],
  ["a column taken out", table((l) => l, (l) => l.replace(/^(\{\w+\} \| [^|]*\|).*/u, "$1"))],
  ["cells joined", written(["| Oak | 1 |", "| Oak | ⟨merged⟩ |"])],
  ["a new table", under("Plain", "| Yew | 1 |", "| Fir | 2 |")],
  ["a new table that ends the text", under("End.", "| Yew | 1 |")],
  ["a table taken out", less(/⟦table|^\{\w+\} \|/u)],
  ["the whole text", (all) => ["# New", "All other.", ...all.slice(-1)]],
];

it("each kind of edit saved with changes tracked is, accepted, the same edit made directly, and rejected, the file as it was", async () => {
  const was = await lines(text);
  const wrong: string[] = [];
  for (const [what, edit] of EDITS) {
    const [direct, tracked] = [await saved(text, edit), await saved(text, edit, { tracked: true })];
    const [accepted, rejected] = [await lines(await decided(tracked.file, "accept")), await lines(await decided(tracked.file, "reject"))];
    if (direct.outcome !== "applied" || tracked.outcome !== "applied" || `${direct.lines}` === `${was}`) wrong.push(`${what}: not written`);
    if (`${accepted}` !== `${direct.lines}`) wrong.push(`${what}, accepted: ${accepted.join("\n")}`);
    if (`${rejected}` !== `${was}`) wrong.push(`${what}, rejected: ${rejected.join("\n")}`);
  }
  expect(wrong).toEqual([]);
});
