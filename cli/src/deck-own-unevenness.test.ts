// The habits and small unevenness a deck came with, a dash list where its other text boxes have none, a title a third
// of an inch off its place, a small caption, are said once in deck.md, with how often and on which slides, and are no
// ⚑ on a piece no save has changed; what a viewer sees as broken keeps its ⚑ there. A piece a save changes or makes has
// every ⚑.
import { copyFileSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const THEME = {
  name: "Office",
  colors: {
    dk1: "000000",
    lt1: "FFFFFF",
    dk2: "44546A",
    lt2: "E7E6E6",
    accent1: "1F5C8A",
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
} as const;

const title = (n: number, up = 0): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  ...(up === 0 ? {} : { box: box(0.92, 0.4 - up, 11.5, 1.45) }),
  body: { paras: [{ runs: [{ text: `Reed cutting ${n}` }] }] },
});

/** `id`: its shape id, which its name ends with. */
const textBox = (id: number, at: readonly [number, number, number, number], lines: readonly string[], size: number, dash = false): GPiece => ({
  kind: "shape",
  name: `TextBox ${id}`,
  textBox: true,
  box: box(...at),
  body: {
    paras: lines.map((text) => ({
      runs: [{ text, size }],
      ...(dash ? { bullet: { char: "–" } } : {}),
    })),
  },
});

/** Two lines of plain words high on the slide and one at its foot, as every slide of the deck has. */
const plain = (): GPiece[] => [
  textBox(2, [0.92, 2.1, 6, 0.9], ["Two punts went out", "Both came back full"], 18),
  textBox(3, [0.92, 6.2, 6, 0.5], ["Counted at the staithe"], 18),
];

const dashes = (): GPiece => textBox(4, [0.92, 3.4, 6, 1.4], ["Bundles tied", "Bundles stacked", "Bundles sold"], 18, true);

const slides = (): GSlide[] =>
  [
    [title(1), ...plain()],
    [title(2), ...plain(), dashes()],
    [title(3), ...plain(), dashes()],
    [title(4, 0.35), ...plain()],
    [title(5), ...plain(), textBox(4, [7.5, 2.1, 5, 1.6], ["Eel traps are counted apart"], 10)],
    // The words of its second box run over the box under it.
    [title(6), ...plain(), textBox(4, [0.92, 5.8, 6, 0.5], ["Dredger back in May", "Tow path shut"], 18)],
  ].map((pieces) => ({ layout: "Title Only", pieces }));

const deck = (): Uint8Array =>
  writePptx({ title: "Reed", theme: THEME, sectionTitleSize: 40, slides: slides(), charts: [], media: [] });

const opened = async (): Promise<string> => {
  const file = written("Reed.pptx", deck());
  expect((await ao("open", file)).exit).toBe(0);
  return file;
};

const flagsOn = (file: string, n: number): string[] =>
  readFileSync(slidePath(file, n), "utf8")
    .split("\n")
    .flatMap((l) => (l.trim().startsWith("⚑") ? [l.trim().replace(/\{[a-z0-9]+\}/gu, "{}")] : []));
const deckMd = (file: string): string => readFileSync(join(`${file}.ao`, "deck.md"), "utf8");
/** deck.md's lines of the deck's own habits. */
const habits = (file: string): string[] => deckMd(file).split("\n").filter((l) => /^- .*: (?:once|twice|\d+ times), on slides? /u.test(l));

const DASH = `a "–" bullet where the deck's other text boxes have no bullet`;

it("says a deck's own habits once in deck.md, on no piece, and keeps the ⚑ of words over other words", async () => {
  const file = await opened();
  expect(habits(file)).toEqual([
    `- ${DASH}: 6 times, on slides 2 and 3`,
    "- up to 0.35 in off the place or size its layout, or the deck's other slides, give it: once, on slide 4",
    "- words of 10 pt with room to grow: once, on slide 5",
  ]);
  expect(deckMd(file)).toContain("leave each as it is unless the request asks for it");
  expect([1, 2, 3, 4, 5].map((n) => flagsOn(file, n))).toEqual([[], [], [], [], []]);
  expect(flagsOn(file, 6)).toEqual([
    expect.stringMatching(/^⚑ overflows by /u),
    expect.stringMatching(/^⚑ in front of text box /u),
  ]);
});

it("gives a piece a save changed every ⚑ it has, none as new, but none to its lines the save left", async () => {
  const file = await opened();
  edit(file, 2, /text box · x 0\.92 y 3\.40/u, (l) => l.replace("y 3.40", "y 3.60"));
  edit(file, 4, /title · /u, (l) => l.replace("Reed cutting 4", "Reed cutting in May"));
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  expect(s.text).not.toContain("New ⚑");
  expect(flagsOn(file, 2)).toEqual([]);
  expect(flagsOn(file, 3)).toEqual([]);
  // An old departure is no save's: nothing offers to put it back.
  expect(flagsOn(file, 4)).toEqual([
    "⚑ 0.35 in above its place (y 0.40, declared by the layout)",
    expect.stringMatching(/^⚑ 0\.35 in higher than on slides 1, 2, 3 and 5 of its layout/u),
  ]);
  expect(habits(file)).toEqual([
    `- ${DASH}: 6 times, on slides 2 and 3`,
    "- words of 10 pt with room to grow: once, on slide 5",
  ]);
});

it("holds a new line of a dash list to the lines beside it, and flags a new box as it flags any", async () => {
  const file = await opened();
  edit(file, 2, /– Bundles sold$/u, (l) => `${l}\n  – Bundles lost`);
  pieceAdded(file, 1, "text box · x 7.50 y 2.10 w 5.00 h 1.60 · words B03A2E on FFFFFF: Wherry hired for the week");
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  expect(flagsOn(file, 2)).toEqual([]);
  expect(flagsOn(file, 1)).toEqual([expect.stringMatching(/^⚑ colour B03A2E, not a theme colour/u)]);
  expect(habits(file)).toContain(`- ${DASH}: 6 times, on slides 2 and 3`);
});

it("takes back the ⚑ of a piece whose change is undone", async () => {
  const file = await opened();
  edit(file, 5, /Eel traps/u, (l) => l.replace("Eel traps are counted apart", "Eel traps are counted on their own"));
  expect((await ao("save", file)).exit).toBe(0);
  expect(flagsOn(file, 5)).toEqual([expect.stringMatching(/^⚑ text 10 pt with room to grow/u)]);
  expect((await ao("undo", file)).exit).toBe(0);
  expect(flagsOn(file, 5)).toEqual([]);
  expect(habits(file)).toContain("- words of 10 pt with room to grow: once, on slide 5");
});

it("copies a slide with its habits as they are, though the copy's pieces have their ⚑", async () => {
  const file = await opened();
  copyFileSync(slidePath(file, 4), join(`${file}.ao`, "slides", "04a.md"));
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/put back|added and deleted lines/u);
  expect(s.exit).toBe(0);
  const titles = [4, 5].map((n) => /^\{[a-z0-9]+\} title · (x \S+ y \S+)/mu.exec(readFileSync(slidePath(file, n), "utf8"))?.[1]);
  expect(titles).toEqual(["x 0.92 y 0.05", "x 0.92 y 0.05"]);
  expect(flagsOn(file, 4)).toEqual([]);
  expect(flagsOn(file, 5)[0]).toMatch(/^⚑ 0\.35 in above its place/u);
});

/** Eight slides of a title, plain words and a table; `title` and `words` are the look slide n's title and words have. */
const looks = (
  look: (n: number) => { readonly title?: Omit<GRun, "text">; readonly words?: Omit<GRun, "text"> },
): Uint8Array =>
  writePptx({
    title: "Wherry",
    theme: THEME,
    sectionTitleSize: 40,
    slides: Array.from({ length: 8 }, (_, i): GSlide => {
      const { title: t, words } = look(i + 1);
      const run = (text: string, l: Omit<GRun, "text"> = {}): GRun => ({ text, ...l });
      return {
        layout: "Title Only",
        pieces: [
          { kind: "shape", name: "Title 1", ph: { type: "title", idx: 0 }, body: { paras: [{ runs: [run(`Wherry ${i + 1}`, t)] }] } },
          {
            kind: "shape",
            name: "TextBox 2",
            textBox: true,
            box: box(0.92, 2.1, 6, 0.9),
            body: { paras: ["Two punts went out", "Both came back full"].map((w) => ({ runs: [run(w, { size: 18, ...words })] })) },
          },
          { kind: "table", name: "Table 3", box: box(0.92, 3.4, 11.5, 3), rows: [["Punt", "Bundles"], ["First", "40"], ["Second", "44"]] },
        ],
      };
    }),
    charts: [],
    media: [],
  });

const LILAC = { color: { slot: "accent5" } } as const;
const APART = "⚑ in colour accent5 where the deck's titles are in colour tx2";

it("flags a colour, a typeface or a size that one or two pieces have on the piece, untouched too, none as a save's", async () => {
  const made = looks((n) => (n === 3 || n === 5 ? { title: LILAC } : n === 6 ? { words: { font: "Candara" } } : {}));
  const small = partsRewritten(
    made,
    (d) => d.slides.slice(7).map((s) => s.part),
    (xml) => xml.replace(/<a:rPr lang="en-US" dirty="0"\/>(?=<a:t>(?:Punt|Bundles|First|Second|4\d)<)/gu, '<a:rPr lang="en-US" sz="1400" dirty="0"/>'),
  );
  const file = written("Wherry.pptx", small);
  expect((await ao("open", file)).exit).toBe(0);
  expect([1, 2, 3, 4, 5].map((n) => flagsOn(file, n))).toEqual([[], [], [APART], [], [APART]]);
  const face = "⚑ font Candara, not a theme font";
  expect(flagsOn(file, 6)).toEqual([face, face]);
  expect(flagsOn(file, 8)).toEqual(["⚑ 14 pt where the deck's other tables are 18 pt"]);
  expect(habits(file)).toEqual([]);
  edit(file, 5, /title · /u, (l) => l.replace("Wherry 5", "Wherry in May"));
  expect((await ao("save", file)).text).not.toContain("New ⚑");
});

it("keeps a look three pieces came with as a habit, though a save leaves it on two", async () => {
  const file = written("Wherry.pptx", looks((n) => (n > 5 ? { title: LILAC } : {})));
  const line = (times: string): string => `- in colour accent5 where the deck's titles are in colour tx2: ${times}`;
  expect((await ao("open", file)).exit).toBe(0);
  expect(habits(file)).toEqual([line("3 times, on slides 6 to 8")]);
  edit(file, 7, /title · /u, (l) => l.replace("words accent5 on", "words tx2 on"));
  expect((await ao("save", file)).exit).toBe(0);
  expect([6, 7, 8].map((n) => flagsOn(file, n))).toEqual([[], [], []]);
  expect(habits(file)).toEqual([line("twice, on slides 6 and 8")]);
});
