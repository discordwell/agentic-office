// Every fact a line of a slide's file holds is written when it is changed, or refused by name with what to write: a
// piece's label, a table's counts, the slide's number, a ⚑ line, a table's fact on a text box, two of one kind. None is
// answered as a line the file already holds, and a line a save leaves alone stays quiet.
import { readFileSync, renameSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, openedAsMade, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const THEME = {
  name: "Office",
  colors: {
    ...{ dk1: "1B1F2A", lt1: "FFFFFF", dk2: "14304A", lt2: "E7E6E6", accent1: "1F4E79", accent2: "C55A11" },
    ...{ accent3: "70AD47", accent4: "FFC000", accent5: "5B9BD5", accent6: "A5A5A5" },
    ...{ hlink: "0563C1", folHlink: "954F72" },
  },
  major: "Calibri Light",
  minor: "Calibri",
};
const title = (text: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text }] }] },
});
const note = (name: string, y: number, text: string): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(1, y, 7, 0.6),
  body: { paras: [{ runs: [{ text, size: 9 }] }] },
});
const rows = [
  ["Loom", "Bolts"],
  ["Warp", "14"],
  ["Treadle", "9"],
];

/** Three slides: two text boxes of 9 pt words, which ao flags; a table of 3 × 2; a title alone. */
const weaving = (): Uint8Array =>
  writePptx({
    ...{ title: "Weaving", theme: THEME, sectionTitleSize: 40, charts: [], media: [] },
    slides: [
      {
        layout: "Title Only",
        pieces: [title("Looms at work"), note("Note 2", 2, "Two looms run all day"), note("Note 3", 3, "One loom rests")],
      },
      {
        layout: "Title Only",
        pieces: [title("Bolts by loom"), { kind: "table", name: "Table 2", box: box(1, 2, 8, 1.5), rows }],
      },
      { layout: "Title Only", pieces: [title("What is next")] },
    ],
  });

const opened = async (): Promise<string> => {
  const file = written("weaving.pptx", weaving());
  expect((await openedAsMade(file)).exit).toBe(0);
  return file;
};

/** The one line of slide `n` that `find` matches, rewritten, and the save's answer. */
async function saved(n: number, find: RegExp, to: (line: string) => string) {
  const file = await opened();
  edit(file, n, find, (l) => {
    expect(to(l)).not.toBe(l);
    return to(l);
  });
  const said = await ao("save", file);
  return { ...said, file };
}

describe("a fact of a line that no save writes is refused with what to write", () => {
  const refused: readonly (readonly [string, number, RegExp, (l: string) => string, RegExp])[] = [
    [
      "a placeholder's label made another's",
      ...([1, /Looms at work/u, (l: string) => l.replace(" title", " subtitle")] as const),
      /the slide's title, and the layout "[^"]+" has no "subtitle" placeholder, but title/u,
    ],
    [
      "a table's counts without the row they count",
      ...([2, / table 3 × 2/u, (l: string) => l.replace("3 × 2", "4 × 2")] as const),
      /"table 4 × 2" counts its rows and columns.*for another row write a `\| … \| … \|` line/u,
    ],
    [
      "the slide's number",
      ...([1, /^# /u, (l: string) => l.replace("slide 1 ", "slide 3 ")] as const),
      /"slide 3" is the slide's place, which its file's name gives: .*rename this file `slides\/03a\.md`/u,
    ],
    [
      "a word its first line has no form for",
      ...([1, /^# /u, (l: string) => `${l} · colour red`] as const),
      /"colour red" is nothing a slide's first line sets: it takes `layout "…"`/u,
    ],
    [
      "a ⚑ line's words",
      ...([1, /^ *⚑ /u, () => "  ⚑ small on purpose"] as const),
      /a ⚑ line is ao's own word of what a viewer sees, and one written by hand is not read/u,
    ],
    [
      "a table's fills on a text box",
      ...([1, /Two looms/u, (l: string) => l.replace(": Two", " · cell fills accent1: Two")] as const),
      /"cell fills accent1" is a table's: write `words X on Y` on its line/u,
    ],
    [
      "a table's style",
      ...([2, / table 3 × 2/u, (l: string) => l.replace(/table style "[^"]*"/u, 'table style "Plain"')] as const),
      /"table style "Plain"" is shown only: .*`cell fills row 1 accent1`/u,
    ],
    [
      "two sizes on one line",
      ...([1, /Two looms/u, (l: string) => l.replace(": Two", " · text 14 pt · text 20 pt: Two")] as const),
      /two `text … pt` on one line: keep one/u,
    ],
  ];
  it.each(refused)("%s", async (_, n, find, to, why) => {
    const { exit, text, file } = await saved(n, find, to);
    expect(text).not.toMatch(/already holds/u);
    expect(text).toMatch(why);
    expect(exit).toBe(1);
    expect((await ao("close", file, "--discard")).exit).toBe(0);
  });
});

it("takes a table's counts typed with the row they count", async () => {
  const file = await opened();
  edit(file, 2, / table 3 × 2/u, (l) => l.replace("3 × 2", "4 × 2"));
  edit(file, 2, /Treadle/u, (l) => `${l}\n  | Heddle | 6 |`);
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/counts its rows/u);
  expect(exit).toBe(0);
  expect(await reread(file, 2)).toMatch(/table 4 × 2[\s\S]*Heddle/u);
});

it("takes the number of a slide its file's new name moves there", async () => {
  const file = await opened();
  const from = slidePath(file, 3);
  edit(file, 3, /^# /u, (l) => l.replace("slide 3 ", "slide 2 "));
  renameSync(from, join(dirname(from), "01a.md"));
  const { exit, text } = await ao("save", file);
  expect(text).not.toMatch(/is the slide's place/u);
  expect(exit).toBe(0);
  expect(await reread(file, 2)).toContain("What is next");
});

it("says of a fit typed by hand that it is worked out, where the save asks nothing else", async () => {
  const typed = (l: string): string => l.replace(" fits", " fits, 9.00 in free");
  const alone = await saved(1, /Two looms/u, typed);
  expect(alone.text).toMatch(/"fits, 9\.00 in free" is worked out from the file, not set/u);
  expect(alone.exit).toBe(1);
  const beside = await saved(1, /Two looms/u, (l) => typed(l).replace("all day", "all night"));
  expect(beside.text).not.toMatch(/worked out from the file/u);
  expect(beside.exit).toBe(0);
  expect(readFileSync(slidePath(beside.file, 1), "utf8")).toContain("all night");
});

/** A new slide's file after the last, on the title's layout, its save's answer and the slide read back. */
async function added(head: string, title: string) {
  const file = await opened();
  const last = slidePath(file, 3);
  const layout = /layout "[^"]+"/u.exec(readFileSync(last, "utf8"))?.[0] ?? "";
  writeFileSync(join(dirname(last), "03a.md"), `# slide · ${layout}${head}\n${title}: Bolts to dye\n`);
  const said = await ao("save", file);
  return { ...said, slide: await reread(file, 4) };
}

describe("a fact of a new line is written with it, or refused by its words", () => {
  it("gives a new slide's title the size, colours and box its line states", async () => {
    const line = "title · x 1.00 y 0.80 w 6.00 h 1.00 · text 30 pt · words FFFFFF on accent1";
    const { exit, slide } = await added("", line);
    expect(slide).toMatch(/title · x 1\.00 y 0\.80 w 6\.00 h 1\.00 · .*text 30 pt · words (?:FFFFFF|lt1) on accent1/u);
    expect(exit).toBe(0);
  });

  it("names a part of a new slide's first line and a fact of its title it does not take, and adds the slide", async () => {
    const { exit, text, slide } = await added(" · colour red", "title · letter spacing 2 pt");
    expect(text).toMatch(/"colour red" is nothing a slide's first line sets/u);
    expect(text).toMatch(/the title placeholder's "letter spacing 2 pt" is no fact a save writes/u);
    expect(exit).toBe(1);
    expect(slide).toContain("Bolts to dye");
  });
});
