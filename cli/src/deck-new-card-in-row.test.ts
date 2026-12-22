// A new card typed among a group's cards, its line and the lines deeper under it: one new piece holding those lines as
// its paragraphs, each in the look of the copied card's in its place. With a box of its own it stands there and the
// group's box grows to hold it; with none it joins the row, and where the narrower cards no longer hold their words all
// of the row's words are made smaller together, headings still larger than their text. A row too narrow for its words
// at a size a slide can be read at takes no card, and nothing of the slide changes.
import { readFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const card = (name: string, x: number, text: string): GPiece => ({
  kind: "shape",
  name: `Card ${name}`,
  geom: "rect",
  box: box(x, 2, 3.6, 1.25),
  fill: { rgb: "E7E6E6" },
  body: {
    paras: [{ runs: [{ text: name, size: 24, bold: true }] }, { runs: [{ text, size: 18 }] }],
  },
});

/** One slide: a group of three cards in a row, each a bold heading over a line of text. */
const cards = (): Uint8Array =>
  writePptx({
    title: "Tansy jobs",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title Only",
        pieces: [
          {
            kind: "shape",
            name: "Title 1",
            ph: { type: "title", idx: 0 },
            body: { paras: [{ runs: [{ text: "Tansy jobs" }] }] },
          },
          {
            kind: "group",
            name: "Jobs",
            box: box(1, 2, 11.2, 1.25),
            children: [
              card("Tansy", 1, "Cut the tansy at noon and tie it in small bunches"),
              card("Betony", 4.8, "Lay it to dry on the racks by the south window"),
              card("Teasel", 8.6, "Hang it head down from the beam in the long shed"),
            ],
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

const LAST = /^ {4}\{[a-z0-9]+\} Hang it/u;

/** The deck opened, the lines of `typed` under the last card's, and saved. */
async function typed(...lines: readonly string[]): Promise<{ file: string; exit: number; text: string }> {
  const file = written("Tansy jobs.pptx", cards());
  await ao("open", file);
  edit(file, 1, LAST, (l) => [l, ...lines].join("\n"));
  return { file, ...(await ao("save", file)) };
}

interface Member {
  readonly box: string;
  readonly sizes: string;
  readonly words: readonly string[];
}

/** The rectangles of a slide's file: each one's box, its words' sizes and its paragraphs. */
function membersOf(text: string): Member[] {
  const out: (Member & { readonly words: string[] })[] = [];
  for (const l of text.split("\n")) {
    const m = /^ {2}\{[a-z0-9]+\} rectangle · (x \S+ y \S+ w \S+ h \S+) .*\btext (\S+ pt)/u.exec(l);
    if (m !== null) out.push({ box: m[1] ?? "", sizes: m[2] ?? "", words: [] });
    const words = /^ {4}\{[a-z0-9]+\} (.+)$/u.exec(l)?.[1];
    if (words !== undefined) out.at(-1)?.words.push(words);
  }
  return out;
}

it("puts a card with a box of its own there, its words the lines under it, and leaves the row as it was", async () => {
  const s = await typed("  rectangle · x 1.00 y 3.80 w 3.60 h 1.25", "    **Orpine**", "    Turn it each day");
  expect(s.exit).toBe(0);
  const now = await reread(s.file, 1);
  const all = membersOf(now);
  expect(all.map((p) => p.box)).toEqual([
    "x 1.00 y 2.00 w 3.60 h 1.25",
    "x 4.80 y 2.00 w 3.60 h 1.25",
    "x 8.60 y 2.00 w 3.60 h 1.25",
    "x 1.00 y 3.80 w 3.60 h 1.25",
  ]);
  expect(all.map((p) => p.sizes)).toEqual(["18–24 pt", "18–24 pt", "18–24 pt", "18–24 pt"]);
  expect(all.at(-1)?.words).toEqual(["**Orpine**", "Turn it each day"]);
  expect(now).toMatch(/ group "Jobs" · x 1\.00 y 2\.00 w 11\.20 h 3\.05$/mu);
});

it("takes an East Asian font on a card whose own words have such letters, though its neighbours' have none", async () => {
  const s = await typed("  rectangle · x 1.00 y 3.80 w 3.60 h 1.25 · East Asian font SimHei", "    每天翻一次");
  expect(s.exit, s.text).toBe(0);
  expect(await reread(s.file, 1)).toMatch(/ rectangle · x 1\.00 y 3\.80 .*· font SimHei: \*\*每天翻一次/u);
});

it("adds a card with no box to the row, all of its words smaller together so that every card's fit", async () => {
  const s = await typed("  Orpine", "    Turn it each day so that it dries through");
  expect(s.exit).toBe(0);
  expect(s.text).toMatch(/all its words are smaller, so that they fit: 18–24 pt now \d\d–\d\d pt/u);
  expect(s.text).not.toContain("overflows");
  const all = membersOf(await reread(s.file, 1));
  expect(all).toHaveLength(4);
  expect(new Set(all.map((p) => / w \S+/u.exec(p.box)?.[0])).size).toBe(1);
  expect(new Set(all.map((p) => p.sizes)).size).toBe(1);
  const [text = 0, heading = 0] = (all[0]?.sizes ?? "").split(/[– ]/u).map(Number);
  expect(text).toBeGreaterThanOrEqual(12);
  expect(text).toBeLessThan(18);
  expect(heading).toBeGreaterThan(text);
  // Typed plain, its heading is bold as its neighbours' are.
  expect(all.at(-1)?.words).toEqual(["**Orpine**", "Turn it each day so that it dries through"]);
});

it("reads a card typed as the group's own are listed, its shape's name over its lines, as those lines", async () => {
  for (const head of ["  rectangle:", "  rectangle"]) {
    const s = await typed(head, "    Orpine", "    Turn it daily");
    expect(s.exit).toBe(0);
    const all = membersOf(await reread(s.file, 1));
    expect(all).toHaveLength(4);
    expect(all.at(-1)?.words).toEqual(["**Orpine**", "Turn it daily"]);
  }
});

it("refuses a card whole where the row's words would fit at no size, and changes nothing", async () => {
  const long = "Turn it each day so that it dries through, and mark on the slate by the door which rack was turned, by whom and when, and what the wind did";
  const s = await typed("  **Orpine**", `    ${long}, with the count of the bunches that were left on each of the four racks`);
  expect(s.exit).toBe(1);
  expect(s.text).toContain("a row of 3 with 1 more is too narrow for its pieces' words, at 12 pt too");
  expect(s.text).toContain("Not saved: no line of the folder was written");
  expect(Buffer.from(readFileSync(s.file)).equals(Buffer.from(cards()))).toBe(true);
  expect(readFileSync(slidePath(s.file, 1), "utf8")).toContain(`  **Orpine**\n    ${long}`);
});

it("refuses a card whole with a line under it that is none of its paragraphs", async () => {
  const s = await typed("  **Orpine**", "    Turn it each day", "      By hand");
  expect(s.exit).toBe(1);
  expect(s.text).toContain("not written: a new member's paragraphs stand on the lines under its line");
  expect(Buffer.from(readFileSync(s.file)).equals(Buffer.from(cards()))).toBe(true);
});
