// A new line typed between two printed lines of a PDF's page is printed there in their look: an entry of a contents
// list with its dots, its number at their right side, its link and its bookmark; a row in its table's columns with its
// rule; a point with its mark. What stands under it goes down with its links and notes, as far as the page has room.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { arrayOf, nameOf, numOf, refOf } from "@agentic-office/service/core/pdf/objects";
import { at, catalogOf, openPdf, pageTree, textString } from "@agentic-office/service/core/pdf/read";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { limitOf } from "./limit.ts";
import { aoPorts } from "./ports.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";
import { inkOf, linesMade, printedWords, wordAt, type PrintedWord } from "./testing/printed-words.ts";

afterEach(removeFolders);

const text = (x: number, y: number, words: string, size = 12): string => `BT /F1 ${size} Tf ${x} ${y} Td (${words}) Tj ET`;
/** An entry with dots from `x`, just after its title, to its number. */
const entry = (y: number, title: string, x: number, n: number): string => [text(72, y, title), text(x, y, ".".repeat(Math.floor((531 - x) / 3.336))), text(533.3, y, String(n))].join("\n");
/** A row with its first two cells set to the left and its last, of Helvetica's even figures, to the right at 340. */
const row = (y: number, name: string, days: string, hire: string): string =>
  [text(80, y, name), text(200, y, days), text(340 - 6.672 * hire.length, y, hire), `72 ${y - 6} m 400 ${y - 6} l S`].join("\n");
const link = (y: number, page: number): string => `<< /Type /Annot /Subtype /Link /Border [0 0 0] /Rect [72 ${y - 3} 540 ${y + 10}] /Dest [${page} 0 R /XYZ 0 792 0] >>`;
const mark = (title: string, page: number, more: string): string => `<< /Title (${title}) /Parent 15 0 R /Dest [${page} 0 R /XYZ 0 792 0] ${more} >>`;

/** Four pages: a contents list with links and bookmarks over a marked line, and `more` drawn on that page; a table with rules, a list, and one full to its foot. */
const file = (more = ""): string =>
  besides({
    "Tandem yard.pdf": textPdf(
      [
        {
          lines: [],
          draw: [text(72, 700, "In this paper", 18), entry(660, "The season in short", 180, 2), entry(640, "Machines", 126, 3), entry(620, "Money", 110, 4), text(72, 560, "The yard opened on 4 April."), more, text(72, 40, "Sheet one")].join("\n"),
          keys: " /Annots [12 0 R 13 0 R 14 0 R 19 0 R]",
        },
        {
          lines: [],
          draw: [text(72, 700, "The season in short", 18), row(660, "Low tandem", "41", "820"), row(640, "Racing pair", "8", "1540"), row(620, "Trailer", "162", "310"), text(72, 570, "All of it was let twice in May.")].join("\n"),
        },
        { lines: [], draw: [text(72, 700, "Machines", 18), ...["Four more child seats", "A second stand", "New locks"].flatMap((t, k) => [text(80, 660 - 20 * k, "\\225"), text(96, 660 - 20 * k, t)])].join("\n") },
        { lines: [], draw: [text(72, 730, "Money", 18), ...Array.from({ length: 36 }, (_, k) => text(72, 700 - 18 * k, `Line ${k + 1} of what the yard paid and to whom it was paid.`))].join("\n") },
      ],
      " /Outlines 15 0 R",
      [
        link(660, 4),
        link(640, 5),
        link(620, 6),
        "<< /Type /Outlines /First 16 0 R /Last 18 0 R /Count 3 >>",
        mark("The season in short", 4, "/Next 17 0 R"),
        mark("Machines", 5, "/Prev 16 0 R /Next 18 0 R"),
        mark("Money", 6, "/Prev 17 0 R"),
        "<< /Type /Annot /Subtype /Highlight /Rect [72 556 230 572] /QuadPoints [72 572 230 572 72 556 230 556] /C [1 1 0] /Contents (Is it so?) >>",
      ],
    ),
  })["Tandem yard.pdf"] ?? "";

const after = (line: string, ...fresh: string[]) => (lines: string[]): string[] => {
  if (!lines.some((l) => l.startsWith(line))) throw new Error(`no line "${line}" in: ${lines.join("\n")}`);
  return lines.flatMap((l) => (l.startsWith(line) ? [l, ...fresh] : [l]));
};
/** A row put in after the one that ends in `cells`. */
const inRow = (cells: string, fresh: string) => (lines: string[]): string[] => lines.map((l) => l.replace(`${cells} · `, () => `${cells} · ${fresh} · `));
/** The words that start on a baseline, from the page's top. */
const on = (words: readonly PrintedWord[], y: number): PrintedWord[] => words.filter((w) => Math.abs(w.y - y) < 0.6);

/** Page 1's annotations, each with its top and foot from the page's top and the page it opens; and the bookmarks. */
async function marksOf(path: string): Promise<{ annots: string[]; bookmarks: string[] }> {
  const ports = aoPorts({}, null, limitOf({}));
  try {
    const pdf = await openPdf(new Uint8Array(readFileSync(path)), ports.of("pdf").pdfium);
    if (!pdf.ok) throw new Error(`${path} does not open`);
    const nodes = pageTree(pdf.doc);
    pdf.engine.close();
    const pageOf = (dest: Parameters<typeof arrayOf>[0]): number => nodes.findIndex((n) => n.ref === refOf(arrayOf(dest)?.[0])) + 1;
    const [first] = nodes;
    const annots = arrayOf(first === undefined ? null : at(pdf.doc, { t: "dict", v: first.dict }, "Annots")) ?? [];
    const say = annots.map((a) => {
      const box = (arrayOf(at(pdf.doc, a, "Rect")) ?? []).map((n) => Math.round(numOf(n) ?? 0));
      const kind = nameOf(at(pdf.doc, a, "Subtype")) ?? "";
      return `${kind} ${792 - (box[3] ?? 0)}-${792 - (box[1] ?? 0)}${kind === "Link" ? ` to ${pageOf(at(pdf.doc, a, "Dest"))}` : ""}`;
    });
    const titles: string[] = [];
    let item = at(pdf.doc, at(pdf.doc, catalogOf(pdf.doc), "Outlines"), "First");
    for (; item !== null; item = at(pdf.doc, item, "Next")) {
      const title = at(pdf.doc, item, "Title");
      titles.push(`${title?.t === "str" ? textString(title.v) : ""} ${pageOf(at(pdf.doc, item, "Dest"))}`);
    }
    return { annots: say.sort(), bookmarks: titles };
  } finally {
    await ports.close();
  }
}

describe("a new entry of a contents list", () => {
  it("has its neighbours' dots, right side, link and bookmark, and what is under it goes down with its links and notes", async () => {
    const pdf = file();
    const save = await linesMade(pdf, after("Machines", "A word from the chair | 4"));
    expect(save.text).toMatch(/"A word from the chair \| 4" is printed .*, with a link and a bookmark to its page, and what stands under it is 20 pt lower\./u);
    expect(save.exit).toBe(0);
    const words = await printedWords(pdf);
    const [fresh, moved] = [on(words, 792 - 620), on(words, 792 - 600)];
    expect(fresh.map((w) => w.text.replace(/\.{9,}/u, "…")).join(" ")).toBe("A word from the chair … 4");
    expect(moved[0]).toMatchObject({ text: "Money", x0: 72 });
    const number = (ws: readonly PrintedWord[]): number => ws.at(-1)?.x1 ?? 0;
    expect(Math.abs(number(fresh) - number(moved))).toBeLessThan(0.2);
    expect((await wordAt(pdf, "opened")).y).toBeCloseTo(792 - 540, 0);
    expect((await wordAt(pdf, "Sheet")).y).toBeCloseTo(792 - 40, 0);
    expect(await marksOf(pdf)).toEqual({
      annots: ["Highlight 240-256", "Link 122-135 to 2", "Link 142-155 to 3", "Link 162-175 to 4", "Link 182-195 to 4"],
      bookmarks: ["The season in short 2", "Machines 3", "A word from the chair 4", "Money 4"],
    });
    expect(folderLines(pdf, "pages/01.md").filter((l) => l.includes("...")).map((l) => l.split(/ ?\.{3}/u)[0])).toEqual(["The season in short", "Machines", "A word from the chair", "Money"]);
  });

  it("goes first in the list, or last where nothing is to go down, and two go in the order typed", async () => {
    const pdf = file();
    const save = await linesMade(pdf, (ls) => after("Money", "What is left 4")(after("# In this paper", "The chair's word 2", "The yard's rules 2")(ls)));
    expect(save.exit).toBe(0);
    const words = await printedWords(pdf);
    expect([660, 640, 620, 600, 580, 560].map((y) => on(words, 792 - y)[0]?.text)).toEqual(["The", "The", "The", "Machines", "Money", "What"]);
    expect((await marksOf(pdf)).bookmarks).toEqual(["The chair's word 2", "The yard's rules 2", "The season in short 2", "Machines 3", "Money 4", "What is left 4"]);
  });

  it("is not printed twice where the page has its title, and gets the number, link and bookmark it lacks", async () => {
    const pdf = file(text(72, 600, "Money owed"));
    const save = await linesMade(pdf, (ls) => ls.map((l) => (l === "Money owed" ? "Money owed 4" : l)));
    expect(save.text).toContain('"Money owed | 4" is on the page already, so it is not printed twice, and has its number, its link and its bookmark now, like those beside it.');
    expect(save.exit).toBe(0);
    const words = on(await printedWords(pdf), 792 - 600);
    expect(words.map((w) => w.text.replace(/\.{9,}/u, "…")).join(" ")).toBe("Money owed … 4");
    expect(words.at(-1)?.x1).toBeCloseTo(540, 0);
    const marks = await marksOf(pdf);
    expect(marks.annots).toContain("Link 182-195 to 4");
    expect(marks.bookmarks).toEqual(["The season in short 2", "Machines 3", "Money 4", "Money owed 4"]);

    const before = readFileSync(pdf);
    const again = await linesMade(pdf, after("Money owed", "Money owed | 4"));
    expect(again.text).toContain('"Money owed | 4" is on the page already, so it is not printed twice.');
    expect(readFileSync(pdf).equals(before)).toBe(true);
    const other = await linesMade(pdf, after("Money owed", "Money owed | 3"));
    expect({ exit: other.exit, why: /the page has that entry already, with 4: change the number in its line/u.test(other.text) }).toEqual({ exit: 1, why: true });
  });

  it("says the number its page has where another is typed", async () => {
    const save = await linesMade(file(), after("Money", "Money and what is left | 4", "Money and what is spent | 9"));
    expect(save.text).toMatch(/"Money and what is left \| 4" is printed .*with a link and a bookmark to its page/u);
    expect(save.text).toMatch(/"Money and what is spent \| 9" is printed (?!.*a link)/u);
  });
});

it("tells of a page put in that the contents list has no entry for it, and the one typed opens that page", async () => {
  const pdf = file();
  await runAo(["open", pdf], {});
  const put = (name: string, edit: (lines: string[]) => string[]): void => writeFileSync(join(`${pdf}.ao`, name), `${edit(folderLines(pdf, name)).join("\n")}\n`);
  put("page-order.md", (ls) => ls.flatMap((l) => (l.includes("page 1") ? [l, "new page"] : [l])));
  const save = await runAo(["save", pdf], {});
  expect(save.text.split("\n").filter((l) => l.includes("no entry"))).toEqual(["The contents on page 1 have no entry for page 2. To list it, write a line in pages/01.md over its first entry: `Its title | 2`."]);
  put("pages/02.md", (ls) => [...ls, "# From the chair"]);
  const now = [["season in short", 3], ["Machines", 4], ["Money", 5]] as const;
  put("pages/01.md", (ls) => after("# In this paper", "From the chair | 2")(ls.map((l) => (l.includes("...") ? l.replace(/\d$/u, String(now.find(([t]) => l.includes(t))?.[1])) : l))));
  const typed = await runAo(["save", pdf], {});
  expect({ exit: typed.exit, told: typed.text.includes("no entry") }).toEqual({ exit: 0, told: false });
  const marks = await marksOf(pdf);
  expect(marks.annots.filter((a) => a.startsWith("Link")).sort()).toEqual(["Link 122-135 to 2", "Link 142-155 to 3", "Link 162-175 to 4", "Link 182-195 to 5"]);
  expect(marks.bookmarks).toEqual(["From the chair 2", "The season in short 3", "Machines 4", "Money 5"]);
});

describe("a new row of a table", () => {
  it("stands in its columns with the rule its neighbours have, and the rows and rules under it go down", async () => {
    const pdf = file();
    const save = await linesMade(pdf, inRow("Low tandem | 41 | 820", "Child seat | 7 | 95"), "02");
    expect(save.exit).toBe(0);
    const words = await printedWords(pdf, 2);
    expect(on(words, 792 - 640).map((w) => [w.text, w.x0])).toEqual([["Child", 80], ["seat", expect.any(Number)], ["7", 200], ["95", 326.7]]);
    expect([620, 600, 550].map((y) => on(words, 792 - y)[0]?.text)).toEqual(["Racing", "Trailer", "All"]);
    const rule = async (y: number): Promise<boolean> => (await inkOf(pdf, { x0: 350, top: 792 - y - 1, x1: 390, bottom: 792 - y + 1 }, 2)) > 0.2;
    expect(await Promise.all([654, 634, 614, 594, 574].map(rule))).toEqual([true, true, true, true, false]);
    expect(folderLines(pdf, "pages/02.md").find((l) => l.includes("Low tandem"))).toBe("Low tandem | 41 | 820 · Child seat | 7 | 95 · Racing pair | 8 | 1540 · Trailer | 162 | 310");
  });

  it("with other cells than the table has is not printed, and is told how to write it", async () => {
    const pdf = file();
    const save = await linesMade(pdf, after("Low tandem", "Child seat | 7 | 95 | new"), "02");
    expect(save.exit).toBe(1);
    expect(save.text).toMatch(/no row of 4 cells beside it that it could be set like: write each cell as a line of its own at its place, `\{N% down, N% across\} Child seat`/u);
  });
});

it("prints a new point of a list with the mark of those round it", async () => {
  const pdf = file();
  const save = await linesMade(pdf, after("• Four", "A lamp for the yard"), "03");
  expect(save.exit).toBe(0);
  const words = await printedWords(pdf, 3);
  expect(on(words, 792 - 620).map((w) => w.text).join(" ")).toBe("• A lamp for the yard");
  expect(on(words, 792 - 620)[1]?.x0).toBeCloseTo(96, 0);
  expect(on(words, 792 - 600).map((w) => w.text).join(" ")).toBe("• New locks");
});

it("prints a line of words between two, and says by how many lines the page has room where it has too little", async () => {
  const pdf = file();
  expect((await linesMade(pdf, after("Low tandem", "It rained for eleven days."), "02")).exit).toBe(0);
  const words = await printedWords(pdf, 2);
  const [rain, all] = [words.find((w) => w.text === "rained"), words.find((w) => w.text === "All")];
  expect((rain?.y ?? 0) + 11).toBeLessThan(all?.y ?? 0);
  const full = await linesMade(pdf, after("# Money", "One more line than the page holds."), "04");
  expect(full.exit).toBe(1);
  expect(full.text).toMatch(/it would stand on "Line 1 of what .*" there \(\d+% down\), and what is under it can go down by (?:no line|1 line) before it meets the foot of the text or what must stay/u);
});
