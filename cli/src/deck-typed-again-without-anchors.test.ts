// Lines of a slide's file typed again without their anchors, as an agent that writes a file whole may leave them. A line
// that shows a piece as the folder showed it is that piece's: its changes are written where it stands, and what no line
// shows, a run's own look, its place among the others, stays. A line that leaves out a look its piece's line showed asks
// for a new piece, and a group's member goes only once the line written in its place is written.
import { readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece, type GRun } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const RED = { rgb: "B03A2E" } as const;

const card = (name: string, x: number, y: number, paras: readonly GRun[][], fill = "F2E6D9"): GPiece => ({
  kind: "shape",
  name,
  geom: "roundRect",
  box: box(x, y, 2.4, 1.2),
  fill: { rgb: fill },
  body: { paras: paras.map((runs) => ({ runs })) },
});

const slides = [
  {
    layout: "Title Only" as const,
    pieces: [
      titleOf("Kiln rota"),
      card("Card 2", 1, 4.6, [[{ text: "Glaze ", size: 16, color: RED }, { text: "room", size: 12 }]]),
      {
        kind: "group",
        name: "Group 3",
        box: box(1, 2, 5.2, 1.2),
        children: [
          card("Card 4", 1, 2, [[{ text: "Bisque", size: 20, bold: true, color: RED }], [{ text: "Tuesday load", size: 12 }]], "D9E8F5"),
          card("Card 5", 3.8, 2, [[{ text: "Raku", size: 20 }]], "F5D9E8"),
        ],
      } as GPiece,
    ],
  },
  {
    layout: "Title and Content" as const,
    pieces: [titleOf("Loads"), contentOf(["Fire at dawn", "Cool all day", "Open at dusk"], { color: RED })],
  },
  { layout: "Title Only" as const, pieces: [titleOf("Trugs"), boxOf("TextBox 2", 3, "Stack them dry", { size: 28 })] },
  {
    layout: "Title Only" as const,
    pieces: [
      titleOf("Shelves"),
      {
        kind: "group",
        name: "Group 2",
        box: box(1, 2, 8, 2.6),
        children: [
          card("Card 3", 1, 2, [[{ text: "Upper shelf", size: 14 }]]),
          {
            kind: "group",
            name: "Group 4",
            box: box(3.8, 2, 5.2, 2.6),
            children: [
              card("Card 5", 3.8, 2, [[{ text: "Jugs", size: 20, color: RED }], [{ text: "ten of them", size: 12 }]], "D9E8F5"),
              card("Card 6", 6.6, 3.4, [[{ text: "Bowls", size: 20 }]], "F5D9E8"),
            ],
          } as GPiece,
        ],
      } as GPiece,
      // Over the card in front of it, which the folder says on a line of its own that names both by their anchors.
      card("Card 7", 1.6, 2.4, [[{ text: "Lower shelf", size: 14 }]]),
    ],
  },
];

/** The deck opened, slide n's lines but its head turned by `to`, saved: the file and the receipt. */
async function typed(n: number, to: (lines: string) => string): Promise<{ file: string; exit: number; text: string }> {
  const file = written("Kiln rota.pptx", smallDeck("Kiln rota", slides));
  await ao("open", file);
  const path = slidePath(file, n);
  const [head = "", ...rest] = readFileSync(path, "utf8").split("\n");
  const lines = rest.join("\n");
  const now = to(lines);
  expect(now).not.toBe(lines);
  writeFileSync(path, [head, now].join("\n"));
  return { file, ...(await ao("save", file)) };
}

/** Every anchor taken out, those a ⚑ line names too. */
const bare = (lines: string): string => lines.replace(/^notes \{\w+\}/mu, "notes").replace(/\{\w+\} ?/gu, "");
const slideXml = (file: string, n: number): string => deckPart(file, `ppt/slides/slide${n}.xml`);
const wordsIn = (xml: string): string[] => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "");
/** The shape of slide n that holds `word`, as its XML. */
const shapeOf = (file: string, n: number, word: string): string =>
  slideXml(file, n)
    .split("<p:sp>")
    .find((s) => wordsIn(s).join("").includes(word)) ?? "";

it.each([1, 2, 3, 4])("finds nothing to write where every line of slide %i is typed again as it was", async (n) => {
  const { file, exit, text } = await typed(n, bare);
  expect(exit, text).toBe(0);
  expect(text).toContain("Nothing to write");
  expect(text).toMatch(/typed again without their anchors, are read as the ones they stand for/u);
  expect(slideXml(file, n)).toBe(deckPart(written("As made.pptx", smallDeck("Kiln rota", slides)), `ppt/slides/slide${n}.xml`));
});

it("writes the changed words of a group's members typed again, each in its own look", async () => {
  const { file, exit, text } = await typed(1, (l) => bare(l).replace("Tuesday", "Friday").replace("Raku", "Saggar"));
  expect(exit, text).toBe(0);
  expect(wordsIn(slideXml(file, 1))).toEqual(["Kiln rota", "Glaze ", "room", "Bisque", "Friday load", "Saggar"]);
  expect(shapeOf(file, 1, "Bisque")).toMatch(/D9E8F5.*sz="2000" b="1".*B03A2E.*Bisque/su);
  expect(shapeOf(file, 1, "Saggar")).toContain("F5D9E8");
});

it("writes the changed words of a group in a group typed again, each in its own look", async () => {
  const { file, exit, text } = await typed(4, (l) => bare(l).replace("ten of them", "nine of them").replace("Bowls", "Plates"));
  expect(exit, text).toBe(0);
  expect(wordsIn(slideXml(file, 4))).toEqual(["Shelves", "Upper shelf", "Jugs", "nine of them", "Plates", "Lower shelf"]);
  expect(shapeOf(file, 4, "Jugs")).toMatch(/D9E8F5.*sz="2000".*B03A2E.*Jugs/su);
  expect(shapeOf(file, 4, "Plates")).toContain("F5D9E8");
});

it("moves a card whose line is typed again at another place, with its looks", async () => {
  const { file, exit, text } = await typed(1, (l) => bare(l).replace("y 4.60", "y 5.40"));
  expect(exit, text).toBe(0);
  expect(text).not.toContain("deleted");
  const moved = shapeOf(file, 1, "room");
  expect(moved).toContain('<a:off x="914400" y="4937760"/>');
  expect(moved).toMatch(/B03A2E.*Glaze .*sz="1200".*room/su);
});

it("keeps the look of each of a body's lines typed again, and writes the one with other words", async () => {
  const { file, exit, text } = await typed(2, (l) =>
    l.replace(/^( *)\{\w+\} (?=•)/gmu, "$1").replace("Cool all day", "Cool overnight"),
  );
  expect(exit, text).toBe(0);
  expect(wordsIn(slideXml(file, 2))).toEqual(["Loads", "Fire at dawn", "Cool overnight", "Open at dusk"]);
  const runs = slideXml(file, 2).match(/<a:r>.*?<\/a:r>/gsu) ?? [];
  expect(runs.filter((r) => r.includes("B03A2E")).map((r) => wordsIn(r)[0])).toEqual(
    expect.arrayContaining(["Fire at dawn", "Open at dusk"]),
  );
});

it("makes a new box of a line that leaves out a look the old one's line showed", async () => {
  const { file, exit, text } = await typed(3, (l) => l.replace(/^\{\w+\} (text box · x [^·]*[^· ]).*$/mu, "$1: Stack them dry"));
  expect(exit, text).toBe(0);
  expect(text).toContain("deleted");
  expect(shapeOf(file, 3, "Stack")).not.toContain('sz="2800"');
});

it("keeps a group's member whose place a line that is not written takes", async () => {
  const { file, exit, text } = await typed(1, (l) =>
    l.replace(/^( *)\{\w+\} rounded rectangle( · x 3\.80[^·\n]*).*$/mu, "$1hexagon$2: Saggar"),
  );
  expect(exit, text).toBe(1);
  expect(wordsIn(slideXml(file, 1))).toContain("Raku");
  expect(text).toContain("so this one stays and its line is back");
});
