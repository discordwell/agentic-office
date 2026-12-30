// What a save and `ao look` say of where a Word file's pages end: each fault a reader minds is named by its page and
// its line of the folder, with the word that puts it right, and nothing is said of an end the file asks for.
import { afterEach, describe, expect, it } from "vitest";
import { typedFeet } from "./typed-foot.ts";
import { bodyLinesOf } from "./page-lines.ts";
import { endMarks } from "./page-marks.ts";
import { spillNote } from "./page-news.ts";
import { noteLine } from "./page-note.ts";
import { saveNotes } from "./page-notes.ts";
import { removeCopies } from "./testing/files.ts";
import { drawn, laidOn, lookedAt } from "./testing/laid.ts";

afterEach(removeCopies);

const WORDS = ["Oats lie in the long bin by the north door.", "Rye goes up the ladder each Tuesday morning.", "Barley waits for the miller and his cart.", "Spelt keeps best under a dry linen sheet.", "Millet is weighed twice before it leaves.", "Maize hangs from the beams all winter long.", "Linseed is pressed on the first of the month.", "Buckwheat fills whatever room is left over."];
/** Lines each in words of its own. */
const text = (from: number, count: number): string[] => Array.from({ length: count }, (_, k) => `${"ABCDEFGHIJKLMNOPQRSTUVWXYZ"[(from + k) % 26] ?? ""}${from + k}. ${WORDS[(from + k) % 8] ?? ""}`);
const BREAK = "⟦page break⟧";
type Pages = readonly (readonly string[])[];
const saved = (lines: readonly string[], pages: Pages): string[] => saveNotes(laidOn(lines, pages)).map(noteLine);
const table = (looks: string, rows: readonly string[]): string[] => [`⟦table · ${rows.length} rows × 2 columns · ${looks}Table Grid⟧`, ...rows.map((r) => `| ${r.replace("/", "|")} |`)];
const cells = (rows: readonly string[]): string[] => rows.map((r) => r.replace(" / ", " "));

describe("a page that holds a few lines alone", () => {
  const ten = text(0, 10);
  it("is named by its lines, with how much less brings them back", () => {
    const [said = "", ...more] = saved([...ten, ...text(10, 2)], [ten, text(10, 2)]);
    expect(more).toEqual([]);
    expect(said).toMatch(/^page 2, the last: it holds only 2 lines, from \{line11\}.* back to page 1/u);
  });
  it("is named where a page break leaves it so, and not where it is the file's own page or holds more", () => {
    expect(saved([...ten, ...text(10, 2), BREAK, ...text(12, 6)], [ten, text(10, 2), text(12, 6)]).join()).toMatch(/^page 2: .*starts a new page/u);
    expect(saved([...ten, BREAK, ...text(10, 2)], [ten, text(10, 2)])).toEqual([]);
    expect(saved([...ten, ...text(10, 6)], [ten, text(10, 6)])).toEqual([]);
  });
  it("is the lines to sign, which the text they sign goes along with", () => {
    const lines = [...ten, "Signed: ____________", "Date: ____________"];
    expect(saved(lines, [ten, lines.slice(10)]).join()).toMatch(/^page 2: it holds only the lines to sign, \{line11\} to \{line12\}.*\[keep with next\] on \{line10\}/u);
  });
  it("is said of a file of one page that now runs onto a second", () => {
    const at = (lines: string[], pages: Pages) => spillNote(laidOn(lines, pages));
    expect(at([...ten, ...text(10, 5)], [ten, text(10, 5)])?.seen).toContain("last 5 lines, from {line11} on");
    expect(at([...ten, "# Annex", ...text(10, 5)], [ten, ["Annex", ...text(10, 5)]])).toBeNull();
  });
});

describe("a heading at a page's foot", () => {
  const lines = [...text(0, 8), "## Rates", ...text(8, 8)];
  const pages = [[...text(0, 8), "Rates"], text(8, 8)];
  it("is named with the words that take it to its text, or the empty line that parts them", () => {
    expect(saved(lines, pages).join()).toMatch(/^page 1: its last line is the heading \{line09\} "Rates".*\[keep with next\] on \{line09\}/u);
    expect(saved(lines.toSpliced(9, 0, ""), pages).join()).toMatch(/without the empty line \{line10\}/iu);
  });
  it("is not named where a page break stands under it", () => {
    expect(saved(lines.toSpliced(9, 0, BREAK), pages)).toEqual([]);
  });
});

describe("a table that a page's end cuts", () => {
  const rows = ["Grain / Sacks", "Oats / 12", "Rye / 30", "Barley / 41", "Spelt / 55"];
  const over = text(0, 30);
  /** The table under so many lines, its first `n` rows on page 1. */
  const cut = (looks: string, n: number, all = rows, head = over): [string[], string[][]] => [["# Store", ...head, ...table(looks, all)], [["Store", ...head, ...cells(all.slice(0, n))], cells(all.slice(n))]];
  it("short, is asked to stay whole", () => {
    expect(saved(...cut("header row · ", 3)).join("\n")).toMatch(/^page 1: the table \{line32\} under "Store" .*\[kept on one page\] on its ⟦table⟧ line/u);
  });
  it("is asked to repeat its first row, and not where it does", () => {
    const long = [...rows, ...text(0, 9).map((w, k) => `${w} / ${60 + k}`)];
    expect(saved(...cut("", 6, long, text(0, 24))).join("\n")).toMatch(/runs onto page 2 \(8 of its 14 rows\).*\[header row\] on its ⟦table⟧ line/u);
    expect(saved(...cut("header row · ", 6, long, text(0, 24)))).toEqual([]);
  });
  it("is named where its first row stands alone at the foot, or its last alone on the next page", () => {
    expect(saved(...cut("", 1)).join("\n")).toMatch(/starts at its foot with its first row alone, \{line33\}.*\[header row\]/u);
    const long = [...rows, ...text(0, 9).map((w, k) => `${w} / ${60 + k}`)];
    expect(saved(...cut("header row · ", 13, long, text(0, 20))).join("\n")).toMatch(/last row alone, \{line36\}\. \[last rows kept\]/u);
  });
  it("inside a row, is asked to keep its rows whole", () => {
    const tall = [...rows.slice(0, 4), `Spelt / ${WORDS.slice(0, 4).join(" ")}`];
    const [lines] = cut("header row · ", 5, tall);
    const pages = [["Store", ...over, ...cells(rows.slice(0, 4)), `Spelt ${WORDS[0] ?? ""}`, WORDS[1] ?? ""], [WORDS[2] ?? "", WORDS[3] ?? ""]];
    expect(saved(lines, pages).join("\n")).toMatch(/ends inside a row of the table \{line32\}.*\[rows not split\]/u);
  });
  it("from the note under it, is asked to keep with it", () => {
    const lines = ["# Store", ...table("", rows), "Weighed on Friday.", "# Keys", ...text(0, 8)];
    expect(lookedAt(lines, [["Store", ...cells(rows)], ["Weighed on Friday.", "Keys", ...text(0, 8)]]).join("\n")).toMatch(/^page 1: the table \{line02\} .*\{line08\}.*\[cells keep with next\]/u);
  });
  it("kept whole and gone to the next page, may break where that leaves a page half empty", () => {
    const long = [...rows, ...text(0, 9).map((w, k) => `${w} / ${60 + k}`)];
    const lines = ["# Store", ...text(0, 8), ...table("", long).map((l, k) => (k === 0 ? `[kept on one page] ${l}` : l))];
    expect(lookedAt(lines, [["Store", ...text(0, 8)], cells(long)]).join("\n")).toMatch(/^page 1: its text ends 29% of the way down.*\{line10\}.*\[last rows kept\]/u);
  });
});

describe("a page full to its foot", () => {
  const FULL = 35;
  it("at the file's end or before a page break is named with its last line, as Word may carry it over", () => {
    expect(saved(text(0, FULL), [text(0, FULL)]).join()).toMatch(/^page 1: it is full by a hair.*\{line35\}/u);
    expect(saved([...text(0, FULL), BREAK, ...text(40, 9)], [text(0, FULL), text(40, 9)]).join()).toMatch(/^page 1: it is full by a hair/u);
    expect(saved([...text(0, 9), "", ...text(9, FULL - 10)], [[...text(0, 9), "", ...text(9, FULL - 10)]]).join()).toMatch(/the empty line \{line10\} taken out/u);
  });
  it("is not named with a line to spare, nor at the end of a longer run", () => {
    expect(saved(text(0, FULL - 1), [text(0, FULL - 1)])).toEqual([]);
    const run = [text(0, FULL), text(40, FULL), text(80, FULL)];
    expect(saved(run.flat(), run)).toEqual([]);
  });
  it("that ends a section begun before it is named by a look with the section and the lines to cut", () => {
    const lines = ["# Store", ...text(0, 40), ...text(40, FULL)];
    const pages = [["Store", ...text(0, 34)], [...text(34, FULL)]];
    expect(lookedAt([...lines.slice(0, 70)], pages).join()).toMatch(/^page 2: it ends the section \{line01\} before the document's end.*less on page 2/u);
  });
});

it("a page that holds only the end of a section is named by a look with the moves that keep it together", () => {
  const lines = [...text(20, 3), "# Store", ...text(0, 14)];
  const first = [...text(20, 3), "Store", ...text(0, 10)];
  expect(lookedAt(lines, [first, text(10, 4)]).join("\n")).toMatch(/^page 2: it holds only the end of the section \{line04\}, 4 lines.*\[keep with next\] on .*\{line14\}.*\[page break before\]/u);
  expect(lookedAt([...lines, "# Keys", ...text(30, 9)], [first, [...text(10, 4), "Keys", ...text(30, 9)]])).toEqual([]);
});

it("a page that a page break leaves mostly empty is named by a look with that break, and not where every part starts a page", () => {
  const lines = [...text(0, 12), ...text(12, 7), BREAK, ...text(20, 12)];
  const pages = [text(0, 12), text(12, 7), text(20, 12)];
  expect(lookedAt(lines, pages).join()).toMatch(/^page 2: its text ends 24% of the way down, and the ⟦page break⟧ line \{line20\}/u);
  expect(lookedAt(["# One", ...lines.slice(0, 20), "# Two", ...text(20, 12), BREAK, "# Three", ...text(40, 9)], [["One", ...text(0, 12)], text(12, 7), ["Two", ...text(20, 12)], ["Three", ...text(40, 9)]])).toEqual([]);
});

describe("where a page ends", () => {
  it("is marked on its line: after it, after which of its words, or inside which row", () => {
    const long = `${WORDS.slice(0, 4).join(" ")}`;
    const rows = ["Grain / Sacks", `Oats / ${long}`];
    const words = (lines: string[], pages: Pages) => endMarks(laidOn(lines, pages));
    expect(words(text(0, 9), [text(0, 5), text(5, 4)])).toEqual([{ anchor: "line05", words: "page 1 ends here" }]);
    expect(words([long, ...text(8, 5)], [WORDS.slice(0, 2), [...WORDS.slice(2, 4), ...text(8, 5)]])).toEqual([{ anchor: "line01", words: expect.stringMatching(/^page 1 ends after ".*Tuesday morning\."$/u) as string }]);
    expect(words(table("", rows), [["Grain Sacks", `Oats ${WORDS[0] ?? ""}`, WORDS[1] ?? ""], WORDS.slice(2, 4)])).toEqual([{ anchor: "line03", words: "page 1 ends inside this row" }]);
  });
  it("is said nowhere where the words on both sides are not the text's", () => {
    expect(endMarks(laidOn(text(0, 9), [text(0, 5), text(6, 3)]))).toEqual([]);
  });
});

it("a page's words leave out what most pages repeat at their edges, page numbers too, and keep a title the header repeats", () => {
  const page = (n: number, words: string[]) => ["Grain store", ...words, `\vPage ${n} of 3`];
  expect(bodyLinesOf(drawn([page(1, ["Rules", ...text(0, 3)]), page(2, text(3, 4)), page(3, text(7, 4))]))).toEqual([["Rules", ...text(0, 3)], text(3, 4), text(7, 4)]);
});

it("a footer typed in the text is known by its page number or by standing at each page's end", () => {
  const { lines } = laidOn([...text(0, 3), "Page 1 of 2", BREAK, ...text(3, 3), "Page 2 of 2"], [[]]);
  expect(typedFeet(lines).map((f) => [f.at, f.number])).toEqual([[3, true], [8, true]]);
  const typed = laidOn([...text(0, 3), "Grain store rules", BREAK, ...text(3, 3), "Grain store rules"], [[]]);
  expect(typedFeet(typed.lines).map((f) => f.at)).toEqual([3, 8]);
});
