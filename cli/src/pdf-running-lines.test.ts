// A page put into a PDF gets the header and footer lines of the pages beside it, with its own number, where it has none
// itself; the numbers the other pages print go on; and what a contents list then says wrong is named.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { linesMade, printedText, printedWords, wordAt, type PrintedWord } from "./testing/printed-words.ts";

afterEach(removeCopies);

const TEXT = ["The yard opened early in April and closed late in September, and all", "the machines but two came back on the day they were due."];
const body = (title: string): string[] => [words(72, 120, title, "B 18"), ...TEXT.map((l, k) => words(72, 150 + 16 * k, l, "F 11"))];
const GREY = "#666666";
const grey = (ops: string): string => `q 0.4 g ${ops} Q`;
/** A page's running lines as `mark` writes them: its name at the head, its number at the foot's right. */
const margins = (n: number, of: number, mark: (ops: string, edge: string) => string = grey): string[] => [
  mark(words(72, 40, "Tandem yard", "I 9"), "Header"),
  mark(words(496, 760, `Page ${n} of ${of}`, "F 9"), "Footer"),
];
/** Marked as what runs in the margins, as a word processor marks it. */
const marked = (ops: string, edge: string): string => `/Artifact <</Type /Pagination /Subtype /${edge}>> BDC\n${grey(ops)}\nEMC`;
const report = (mark?: typeof marked): string =>
  written("Season report.pdf", drawnPdf(["Machines", "Repairs", "Money", "Members"].map((t, k) => [...body(t), ...margins(k + 1, 4, mark)])));

/** `file` saved with `line` put under the line of its page `after`, 0 for the list's start. */
async function put(file: string, after: number, line = "new page"): Promise<{ exit: number; text: string }> {
  await runAo(["open", file], {});
  const order = join(`${file}.ao`, "page-order.md");
  const lines = readFileSync(order, "utf8").split("\n");
  const first = lines.findIndex((l) => l.startsWith("{"));
  writeFileSync(order, lines.toSpliced(first + after, 0, line).join("\n"));
  return runAo(["save", file], {});
}
/** Another file beside `file`. */
function beside(file: string, name: string, pages: readonly (readonly string[])[]): void {
  writeFileSync(join(dirname(file), name), drawnPdf(pages));
}
/** The words a page prints at its head or foot. */
const inMargins = (all: readonly PrintedWord[]): PrintedWord[] => all.filter((w) => w.y < 60 || w.y > 740);
const saying = (all: readonly PrintedWord[]): string => inMargins(all).map((w) => w.text).join(" ");
const margin = async (file: string, page: number): Promise<string> => saying(await printedWords(file, page));

describe("a new page of a file with running lines", () => {
  it.each([
    ["drawn as any words", undefined],
    ["marked as running", marked],
  ])("%s has them, and the others' numbers go on", async (_, mark) => {
    const file = report(mark);
    const save = await put(file, 1);
    expect(save.exit).toBe(0);
    expect(await Promise.all([1, 2, 3, 4, 5].map((n) => margin(file, n)))).toEqual([1, 2, 3, 4, 5].map((n) => `Tandem yard Page ${n} of 5`));
    const [first, second] = [inMargins(await printedWords(file, 1)), inMargins(await printedWords(file, 2))];
    const look = (w: PrintedWord): unknown => ({ x0: w.x0, y: w.y, font: w.font, size: w.size, colour: w.colour });
    expect(second.map(look)).toEqual(first.map(look));
    expect(second.map((w) => w.colour)).toContain(GREY);
    expect(save.text).toContain('Page 2 has the header and footer lines of the pages beside, "Tandem yard" and "Page 2 of 5", and the numbers on the other pages are counted on, "Page 1 of 5" to "Page 5 of 5".');
    expect((await runAo(["undo", file], {})).exit).toBe(0);
    expect(await margin(file, 2)).toBe("Tandem yard Page 2 of 4");
    expect(await printedText(file, 2)).toContain("Repairs");
  });

  it("has those of the page after it where the one before is a cover with none", async () => {
    const pages = [[words(72, 300, "A season at the yard", "B 28")], ...[1, 2, 3].map((n) => [...body(`On ${n}`), words(300, 760, `${n}`, "F 9")])];
    const file = written("Season report.pdf", drawnPdf(pages));
    await put(file, 1);
    expect(await Promise.all([1, 2, 3, 4, 5].map((n) => margin(file, n)))).toEqual(["", "1", "2", "3", "4"]);
  });

  it("has its number on the side of facing pages its number is on", async () => {
    const page = (n: number): string[] => [...body("The yard"), words(n % 2 === 0 ? 72 : 536, 760, `${n}`, "F 9")];
    const file = written("Season report.pdf", drawnPdf([1, 2, 3, 4, 5, 6].map(page)));
    await put(file, 3);
    expect(inMargins(await printedWords(file, 4)).map((w) => [w.text, w.x0])).toEqual([["4", 72]]);
  });

  it("has no heading that counts parts, and leaves theirs", async () => {
    const file = written("Season report.pdf", drawnPdf([1, 2, 3, 4].map((n) => [words(72, 90, `Part ${n}`, "B 18"), ...body("The yard").slice(1)])));
    const save = await put(file, 1);
    expect(save.text).not.toContain("header and footer");
    expect(await printedText(file, 2)).toBe("");
    expect(await printedText(file, 3)).toContain("Part 2");
  });
});

describe("a page brought from another file", () => {
  it("has the running lines where it has none of its own", async () => {
    const file = report();
    beside(file, "Letter.pdf", [[words(72, 120, "Dear members,", "F 11")]]);
    await put(file, 2, 'page 1 of "Letter.pdf"');
    expect(await printedText(file, 3)).toBe("Dear members, Tandem yard Page 3 of 5");
  });

  it("keeps the number it came with, and is not counted with the others", async () => {
    const file = report();
    beside(file, "Rules.pdf", [1, 2].map((n) => [...body("Rules"), words(290, 760, `Page ${n} of 2`, "F 9")]));
    const save = await put(file, 4, 'all of "Rules.pdf"');
    expect(save.text).toContain('Pages 5-6 keep the page numbers they came with, "Page 1 of 2" to "Page 2 of 2".');
    expect(await margin(file, 4)).toBe("Tandem yard Page 4 of 4");
    expect(await margin(file, 6)).toBe("Page 2 of 2");
  });

  it("is named where words of its own stand in a line's place, and nothing is printed over them", async () => {
    const file = report();
    beside(file, "Letter.pdf", [[words(72, 41, "From the chair of the yard", "F 11")]]);
    const save = await put(file, 2, 'page 1 of "Letter.pdf"');
    expect(save.text).toContain('Page 3 has no "Tandem yard": something else stands in its place there.');
    expect(await printedText(file, 3)).toBe("From the chair of the yard Page 3 of 5");
  });
});

describe("a contents list of a file a page is put into", () => {
  it("is named with the numbers its entries should have", async () => {
    const entries = [["Repairs", 2], ["Money", 3]].map(([t, n], k) => words(72, 220 + 18 * k, `${t} ........................................ ${n}`, "F 11"));
    const file = written("Season report.pdf", drawnPdf([[...body("Machines"), ...entries], body("Repairs"), body("Money")]));
    const save = await put(file, 1);
    expect(save.text).toContain('The contents on page 1 still have the old page numbers: "Repairs" says 2 and is on page 3, "Money" says 3 and is on page 4. Write the new ones in pages/01.md.');
  });
});

describe("a running line typed on a page", () => {
  it("that has it is not printed twice", async () => {
    const file = report();
    await put(file, 1);
    const save = await linesMade(file, (l) => [...l, "Dear members,", "Page 2 of 5"], "02");
    expect(save.exit).toBe(0);
    expect(save.text).toContain('"Page 2 of 5" is on the page already');
    expect(await printedText(file, 2)).toBe("Tandem yard Page 2 of 5 Dear members,");
  });

  it("that has none goes where theirs stands, in their look", async () => {
    const plain = body("Members");
    const file = written("Season report.pdf", drawnPdf([1, 2, 3, 4].map((n) => (n === 4 ? plain : [...body("The yard"), ...margins(n, 4)]))));
    await linesMade(file, (l) => [...l, "Page 4 of 4"], "04");
    const [own, theirs] = [await wordAt(file, "Page", 4), await wordAt(file, "Page", 3)];
    expect(own).toEqual(theirs);
  });
});
