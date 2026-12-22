// A table whose cells are coloured by their words keeps each word's colour through a save: a row taken out and typed
// again without its anchors, a new row whose word only another table of the deck has, and a cell whose word changes
// each take the fill and the words' colour of their word, never another word's. A word no cell of the deck has gets no
// fill, and the receipt says so with the line that fills it; where the old word stood on that cell alone, as a heading
// or a row's name does, the cell keeps its colours.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { bodyRows, rowsPut, stateDeck, type Fills } from "./testing/state-table.ts";

afterEach(removeCopies);

const FILLS: Fills = { halted: "C0392B on FFEE99", slow: "F6B26B", fine: "93C47D" };
const LIFTS = ["ref | lift | state", "g-4 | north mast | halted", "g-6 | tail winch | halted", "g-2 | long jib | slow", "g-3 | hook block | slow", "g-1 | slew ring | fine"];
const bare = (line: string): string => line.replace(/\{[a-z0-9]+\} /gu, "");

describe("a table whose cells are coloured by their words", () => {
  it("gives new rows in place of deleted ones the colours their words had before the save", async () => {
    const file = await stateDeck([LIFTS], FILLS);
    const taken: string[] = [];
    rowsPut(file, 2, /\} halted \|$/u, (l) => {
      taken.push(bare(l).replace("| g-", "| h-"));
      return [];
    });
    rowsPut(file, 2, /\} g-1 \|/u, (l) => [l, ...taken]);
    const s = await ao("save", file);
    expect(s.text).toMatch(/row added: "h-6 \| tail winch \| halted", "halted" filled C0392B, words FFEE99, as the row of "g-4" had it before this save$/mu);
    expect(bodyRows(file, 2)).toEqual([
      "g-2 | long jib | slow F6B26B",
      "g-3 | hook block | slow F6B26B",
      "g-1 | slew ring | fine 93C47D",
      "h-4 | north mast | halted C0392B on FFEE99",
      "h-6 | tail winch | halted C0392B on FFEE99",
    ]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("gives them those colours where every row that stays is in one colour", async () => {
    const file = await stateDeck([LIFTS.slice(0, 5)], FILLS);
    const taken: string[] = [];
    rowsPut(file, 2, /\} halted \|$/u, (l) => {
      taken.push(bare(l));
      return [];
    });
    rowsPut(file, 2, /\} g-3 \|/u, (l) => [l, ...taken]);
    expect((await ao("save", file)).exit).toBe(0);
    expect(bodyRows(file, 2).slice(2)).toEqual(["g-4 | north mast | halted C0392B on FFEE99", "g-6 | tail winch | halted C0392B on FFEE99"]);
  });

  it("gives a new row the colours its word has in another table, where its own table lacks the word", async () => {
    const file = await stateDeck([LIFTS, ["ref | lift | state", "g-5 | rope drum | fine"]], FILLS);
    rowsPut(file, 3, /\} g-5 \|/u, (l) => [l, "  | g-9 | cab glass | halted |"]);
    const s = await ao("save", file);
    expect(s.text).toMatch(/row added: "g-9 \| cab glass \| halted", "halted" filled C0392B, words FFEE99, as in the row of "g-4" in table \{[a-z0-9]+\} of slides\/02-/u);
    expect(bodyRows(file, 3)).toEqual(["g-5 | rope drum | fine 93C47D", "g-9 | cab glass | halted C0392B on FFEE99"]);
  });

  it("leaves a new row's word that no cell of the deck has with no fill, and says how to fill it", async () => {
    const file = await stateDeck([["ref | lift | state", "g-5 | rope drum | fine"]], FILLS);
    rowsPut(file, 2, /\} g-5 \|/u, (l) => [l, "  | g-9 | cab glass | halted |"]);
    const s = await ao("save", file);
    expect(s.text).toMatch(/"halted" with no fill of its own/u);
    expect(s.text).toMatch(/to fill "halted", write `cell fills \{anchor\} RRGGBB` on the table's line/u);
    expect(bodyRows(file, 2)).toEqual(["g-5 | rope drum | fine 93C47D", "g-9 | cab glass | halted"]);
  });

  it("puts a cell whose word changes in its new word's colours, two that change places too", async () => {
    const file = await stateDeck([LIFTS], FILLS);
    rowsPut(file, 2, /\} g-1 \|/u, (l) => [l.replace(" fine |", " halted |")]);
    rowsPut(file, 2, /\} g-6 \|/u, (l) => [l.replace(" halted |", " fine |")]);
    const s = await ao("save", file);
    expect(s.text).toMatch(/\{[a-z0-9]+\} filled C0392B, words FFEE99, as in the row of "g-4"$/mu);
    expect(s.text).toMatch(/\{[a-z0-9]+\} filled 93C47D, as the row of "g-1" had it before this save$/mu);
    expect(bodyRows(file, 2)).toEqual([
      "g-4 | north mast | halted C0392B on FFEE99",
      "g-6 | tail winch | fine 93C47D",
      "g-2 | long jib | slow F6B26B",
      "g-3 | hook block | slow F6B26B",
      "g-1 | slew ring | halted C0392B on FFEE99",
    ]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("takes the fill off a cell whose new word no cell has, and gives the line that keeps it", async () => {
    const file = await stateDeck([LIFTS], FILLS);
    rowsPut(file, 2, /\} g-2 \|/u, (l) => [l.replace(" slow |", " scrapped |")]);
    const s = await ao("save", file);
    const anchor = /\{([a-z0-9]+)\} without the fill F6B26B it had as "slow": no other cell says "scrapped"\n {2}to keep it, write `cell fills \{\1\} F6B26B` on the table's line$/mu.exec(s.text)?.[1];
    expect(anchor).toBeDefined();
    expect(bodyRows(file, 2)[2]).toBe("g-2 | long jib | scrapped");
    const path = slidePath(file, 2);
    writeFileSync(path, readFileSync(path, "utf8").replace(" · cell fills ", ` · cell fills {${anchor ?? ""}} 7F7F7F, `));
    expect((await ao("save", file)).exit).toBe(0);
    expect(bodyRows(file, 2)[2]).toBe("g-2 | long jib | scrapped 7F7F7F");
  });

  it("names the fill and the words' colour it takes off, in a line that puts both back", async () => {
    const file = await stateDeck([LIFTS], FILLS);
    rowsPut(file, 2, /\} g-6 \|/u, (l) => [l.replace(" halted |", " scrapped |")]);
    const s = await ao("save", file);
    expect(s.text).toContain('without the fill C0392B and the words\' colour FFEE99 it had as "halted": no other cell says "scrapped"');
    const [fills = "", inks = ""] = /to keep them, write `(cell fills [^`·]*) · (cell text [^`]*)` on the table's line$/mu.exec(s.text)?.slice(1) ?? [];
    const path = slidePath(file, 2);
    const kept = readFileSync(path, "utf8").replace(" · cell fills ", ` · ${fills}, `).replace(" · cell text ", ` · ${inks}, `);
    writeFileSync(path, kept);
    expect((await ao("save", file)).exit).toBe(0);
    expect(bodyRows(file, 2)[1]).toBe("g-6 | tail winch | scrapped C0392B on FFEE99");
  });

  it("fills a cell as the table's line names it, whatever its new word", async () => {
    const file = await stateDeck([LIFTS], FILLS);
    rowsPut(file, 2, /\} g-1 \|/u, (l) => [l.replace(" fine |", " halted |")]);
    const path = slidePath(file, 2);
    writeFileSync(path, readFileSync(path, "utf8").replace(" 93C47D", " 9900FF"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(bodyRows(file, 2)[4]).toBe("g-1 | slew ring | halted 9900FF");
  });

  it("puts a cell of a row moved here from another table, its word changed, in its new word's colours", async () => {
    const file = await stateDeck([LIFTS, ["ref | lift | state", "g-5 | rope drum | fine", "g-7 | cab glass | slow"]], FILLS);
    let row = "";
    rowsPut(file, 3, /\} g-7 \|/u, (l) => {
      row = l.replace(" slow |", " halted |");
      return [];
    });
    rowsPut(file, 2, /\} g-1 \|/u, (l) => [l, row]);
    const s = await ao("save", file);
    expect(s.text).toMatch(/each cell as it looked there, but "halted" filled C0392B, words FFEE99, as in the row of "g-4"$/mu);
    expect(bodyRows(file, 2)[5]).toBe("g-7 | cab glass | halted C0392B on FFEE99");
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("puts a row copied with its anchors in its new word's colours, and keeps the copied row's for a word no cell has", async () => {
    const file = await stateDeck([LIFTS, ["ref | lift | state", "g-5 | rope drum | fine", "g-7 | cab glass | slow"]], FILLS);
    let row = "";
    rowsPut(file, 3, /\} g-7 \|/u, (l) => {
      row = l;
      return [l];
    });
    const copy = (l: string, ref: string, state: string): string => l.replace(/ g-\d \|/u, ` ${ref} |`).replace(/ [a-z]+ \|$/u, ` ${state} |`);
    rowsPut(file, 2, /\} g-1 \|/u, (l) => [l, copy(l, "g-8", "halted"), copy(l, "g-9", "scrapped"), copy(row, "h-1", "fine"), copy(row, "h-2", "scrapped")]);
    const s = await ao("save", file);
    expect(bodyRows(file, 2).slice(4)).toEqual([
      "g-1 | slew ring | fine 93C47D",
      "g-8 | slew ring | halted C0392B on FFEE99",
      "g-9 | slew ring | scrapped 93C47D",
      "h-1 | cab glass | fine 93C47D",
      "h-2 | cab glass | scrapped F6B26B",
    ]);
    expect(s.text).toMatch(/"halted" filled C0392B, words FFEE99, as in the row of "g-4"$/mu);
    expect(s.text).toMatch(/"scrapped" filled 93C47D, as the row of "g-1", which its line copies$/mu);
    expect(s.text).not.toMatch(/with no fill/u);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("puts a whole row in the colour of the row with its new word, where each row is one colour", async () => {
    const rows = ["lift | state", "north mast | halted", "tail winch | slow", "long jib | slow"];
    const file = await stateDeck([rows], { halted: "C0392B", "north mast": "C0392B", slow: "F6B26B", "tail winch": "F6B26B", "long jib": "F6B26B" });
    rowsPut(file, 2, /\} long jib \|/u, (l) => [l.replace(" slow |", " halted |")]);
    const s = await ao("save", file);
    expect(s.text).toMatch(/the row of \{[a-z0-9]+\} filled C0392B, as in the row of "north mast"$/mu);
    expect(bodyRows(file, 2)).toEqual(["north mast C0392B | halted C0392B", "tail winch F6B26B | slow F6B26B", "long jib C0392B | halted C0392B"]);
  });
});

describe("a cell that keeps its colours though its words change", () => {
  it("keeps them where the save renames each state, as a translation does", async () => {
    const file = await stateDeck([LIFTS], FILLS);
    const said: Readonly<Record<string, string>> = { state: "zustand", halted: "steht", slow: "langsam", fine: "gut" };
    rowsPut(file, 2, /^ {2}\| \{/u, (l) => [l.replace(/ ([a-z]+) \|$/u, (_, w: string) => ` ${said[w] ?? w} |`)]);
    expect((await ao("save", file)).text).not.toMatch(/with no fill/u);
    expect(bodyRows(file, 2).map((r) => r.split(" | ")[2])).toEqual(["steht C0392B on FFEE99", "steht C0392B on FFEE99", "langsam F6B26B", "langsam F6B26B", "gut 93C47D"]);
  });

  it("keeps them where its new words hold the old, and where it alone is marked among names", async () => {
    const file = await stateDeck([LIFTS, ["lift | rigger", "north mast | odo", "tail winch | orsk", "long jib | vint"]], { ...FILLS, orsk: "FFFF00" });
    rowsPut(file, 2, /\} g-2 \|/u, (l) => [l.replace(" slow |", " slow, gale |")]);
    rowsPut(file, 3, /\} tail winch \|/u, (l) => [l.replace(" orsk |", " orske |")]);
    expect((await ao("save", file)).exit).toBe(0);
    expect(bodyRows(file, 2)[2]).toBe("g-2 | long jib | slow, gale F6B26B");
    expect(bodyRows(file, 3)[1]).toBe("tail winch | orske FFFF00");
  });

  it("keeps them in a heading filled by hand, in the first row of a table with no header marked and in a second row of headings", async () => {
    const rows = ["gang | spring | autumn", "berths | early | late", "north mast | 11 | 4", "tail winch | 12 | 6"];
    const dark = Object.fromEntries("gang,spring,autumn,berths,early,late".split(",").map((w) => [w, "1F3A5F on FFEE99"]));
    const file = await stateDeck([rows], { ...dark, "north mast": "DDE6F0", "tail winch": "DDE6F0" });
    const path = slidePath(file, 2);
    writeFileSync(path, readFileSync(path, "utf8").replace(" · cell fills ", " · no header row marked · cell fills "));
    expect((await ao("save", file)).exit).toBe(0);
    rowsPut(file, 2, /\} gang \|/u, (l) => [l.replace(" gang |", " crew |")]);
    rowsPut(file, 2, /\} berths \|/u, (l) => [l.replace(" berths |", " moorings |").replace(" late |", " last |")]);
    expect((await ao("save", file)).text).not.toMatch(/no other cell/u);
    expect(readFileSync(path, "utf8")).toMatch(/ · cell fills row 1 1F3A5F, row 2 1F3A5F, /u);
    expect(bodyRows(file, 2)[0]).toBe("moorings 1F3A5F on FFEE99 | early 1F3A5F on FFEE99 | last 1F3A5F on FFEE99");
  });

  it("keeps them where each row's name has a colour of its own and one or two are renamed", async () => {
    const rows = ["quay | boats", "north | 11", "mill | 12", "lock | 13", "pier | 14"];
    const file = await stateDeck([rows], { north: "1F5C99 on FFEE99", mill: "C55A11 on FFEE99", lock: "38761D on FFEE99", pier: "674EA7 on FFEE99" });
    rowsPut(file, 2, /\} north \|/u, (l) => [l.replace(" north |", " marina |")]);
    rowsPut(file, 2, /\} lock \|/u, (l) => [l.replace(" lock |", " sluice |")]);
    expect((await ao("save", file)).text).not.toMatch(/no other cell/u);
    expect(bodyRows(file, 2)).toEqual(["marina 1F5C99 on FFEE99 | 11", "mill C55A11 on FFEE99 | 12", "sluice 38761D on FFEE99 | 13", "pier 674EA7 on FFEE99 | 14"]);
  });
});
