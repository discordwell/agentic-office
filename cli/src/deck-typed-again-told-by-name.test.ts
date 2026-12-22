// Lines of a slide typed again without anchors that only their name or a look without its anchor tells: a picture, a
// chart or a table that is the only one like it stays the piece it is at another box and with other words; a table whose
// line gives cells a fill of their own names those cells no more; and an arrow names its ends by their sides alone, the
// words beside it no arrow.
import { readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { beside, chartOpened, joined, step } from "./testing/flow-chart.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const TYPED = /typed again without (?:its anchor|their anchors)/u;

/** Slide n's lines under its first, their anchors taken out, turned by `to` and saved. */
async function typed(file: string, n: number, to: (lines: string) => string): Promise<{ exit: number; text: string }> {
  const path = slidePath(file, n);
  const [head = "", ...rest] = readFileSync(path, "utf8").split("\n");
  const bare = rest.join("\n").replace(/^notes \{\w+\}/mu, "notes").replace(/\{\w+\} ?/gu, "");
  writeFileSync(path, [head, to(bare)].join("\n"));
  return ao("save", file);
}

const KILN: GPiece = { kind: "picture", name: "Kiln", alt: "The kiln at dusk", box: box(1, 2, 4, 2), media: 0 };
const POTS: GPiece = { kind: "chart", name: "Chart 3", box: box(1, 2, 6, 4), chart: 0 };
const WARES: GPiece = {
  kind: "table",
  name: "Table 3",
  box: box(1, 2, 5, 1.2),
  rows: [
    ["Ware", "Fired"],
    ["Mugs", "120"],
  ],
};

async function kilns(...pieces: readonly GPiece[]): Promise<string> {
  const chart = { title: "Pots by kiln", categories: ["North", "South"], series: [{ name: "Mugs", values: [120, 95] }] };
  const slides = [{ layout: "Title Only" as const, pieces: [titleOf("What we fired"), ...pieces] }];
  const file = written("Kilns.pptx", smallDeck("Kilns", slides, [{ w: 80, h: 40, bands: ["7FA3B5"] }], [chart]));
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}
const slideOf = (file: string): string => deckPart(file, "/ppt/slides/slide1.xml");
const joinsOf = (file: string): string[] => slideOf(file).match(/<a:(?:st|end)Cxn [^>]*>/gu) ?? [];
const fillsOf = (file: string): string[] =>
  [...slideOf(file).matchAll(/<a:tcPr\b[^>]*>.*?<\/a:tcPr>/gsu)].flatMap(([c]) => /<a:solidFill><a:srgbClr val="(\w+)"/u.exec(c.replace(/<a:ln\w.*<\/a:ln\w>/su, ""))?.[1] ?? []);
/** The names and numbers of the slide's pieces, which a piece made anew would change. */
const idsOf = (file: string): string[] => slideOf(file).match(/<p:cNvPr id="\d+" name="[^"]*"/gu) ?? [];

describe("a line typed again without its anchor", () => {
  it.each<[string, GPiece, (l: string) => string]>([
    ["a picture", KILN, (l) => l.replace("The kiln at dusk", "The kiln at dawn")],
    ["a chart", POTS, (l) => l.replace("120", "130")],
    ["a table", WARES, (l) => l.replace("120", "130")],
  ])("is %s's that is the only one like it, at another box and with other words", async (_, piece, words) => {
    const file = await kilns(piece);
    const was = idsOf(file);
    const s = await typed(file, 1, (l) => words(l.replace("x 1.00 y 2.00", "x 1.50 y 2.40")));
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toMatch(TYPED);
    expect(s.text).toMatch(/moved to x 1\.50 y 2\.40/u);
    expect(s.text).not.toMatch(/deleted|ot written/u);
    expect(idsOf(file)).toEqual(was);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("is not told by its name where another piece on the slide has it", async () => {
    const file = await kilns(KILN, { ...KILN, box: box(6, 2, 4, 2) } as GPiece);
    const path = slidePath(file, 1);
    const text = readFileSync(path, "utf8");
    writeFileSync(path, text.replace(/\{\w+\} (picture "Kiln" · )x 1\.00 y 2\.00/u, "$1x 1.50 y 2.40"));
    expect((await ao("save", file)).text).not.toMatch(TYPED);
  });

  it("is a table's whose line gives a cell its own fill, and the cell keeps it", async () => {
    const file = await kilns(WARES);
    const cell = /\{\w+\} Fired/u.exec(readFileSync(slidePath(file, 1), "utf8"))?.[0].slice(0, 8) ?? "";
    edit(file, 1, /\} table \d/u, (l) => `${l} · cell fills row 1 ECF0F1, ${cell} 3C8D5A`);
    expect((await ao("save", file)).exit).toBe(0);
    const was = [idsOf(file), fillsOf(file)];
    expect(was[1]).toEqual(["ECF0F1", "3C8D5A"]);
    const s = await typed(file, 1, (l) => l.replace("| 120 |", "| 130 |"));
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toMatch(/: 1 change written\.\n- .*: "120" → "130"$/mu);
    expect([idsOf(file), fillsOf(file)]).toEqual(was);
  });

  it("is that of an arrow by the sides it names, and that of the words beside it", async () => {
    const file = await chartOpened([
      step("card the wool", 0.6, 2),
      step("lay the batt", 3, 2),
      joined("card the wool", "lay the batt", [2.2, 2.4, 0.8, 0]),
      beside("damp", 2.35, 2.05),
    ]);
    expect(readFileSync(slidePath(file, 1), "utf8")).toMatch(/ · beside \{\w+\}/u);
    const was = joinsOf(file);
    expect(was).toHaveLength(2);
    const s = await typed(file, 1, (l) => l.replace(": damp", ": dry"));
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toMatch(/: 1 change written\.\n- .*: "damp" → "dry"$/mu);
    expect(joinsOf(file)).toEqual(was);
  });
});
