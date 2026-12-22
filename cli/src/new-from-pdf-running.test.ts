// ao new <file.docx> --from <file.pdf>: a line at the head or foot of a page is left out of the body as a running one only
// where the same words stand there page after page, or a number that counts the pages; a line alike but for its digits, as
// a bill's number or a lesson's heading, is the page's own and stays. The pages are drawn by hand.
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, turned, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { wordFactsOf } from "./testing/pdf-word.ts";

afterAll(removeCopies);
const MS = 120_000;

/** What the pages drawn are made into: each paragraph as "style words", and the receipt's lines on what was left out and on the header and footer. */
async function made(pages: readonly (readonly string[])[]): Promise<{ lines: string[]; left: string; heads: string; margins: string }> {
  const pdf = written("drawn.pdf", drawnPdf(pages));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return {
    lines: wordFactsOf(docx).paragraphs.map((p) => (p.style === null ? p.text : `${p.style}: ${p.text}`)),
    left: out.text.split("\n").find((l) => l.startsWith("Left out of the body")) ?? "",
    heads: out.text.split("\n").find((l) => l.startsWith("The running heads")) ?? "",
    margins: /, margins ([^;.]+)/u.exec(out.text)?.[1] ?? "",
  };
}

const text = (down: number, ...lines: string[]): string[] => lines.map((l, k) => words(72, down + 14 * k, l, "F 11"));

describe("lines at the head or foot of the pages alike but for their digits", () => {
  it("stay in the body: a bill a page, its number at the top and its sum at the foot", async () => {
    const bill = (n: string, who: string, sum: string): string[] => [
      words(72, 60, `Bill ${n}`, "B 11"),
      ...text(110, `For the hire of the boat by ${who}, one day in May.`, "Please pay within thirty days."),
      ...text(740, `Owed in all: ${sum} euros`),
    ];
    const m = await made([
      bill("1041", "the school", "1250.00"),
      bill("1048", "the rowers", "1560.00"),
      bill("1055", "the mill", "1870.00"),
    ]);
    const all = m.lines.join(" ");
    for (const own of ["Bill 1041", "Bill 1048", "Bill 1055", "all: 1250.00 euros", "all: 1560.00 euros", "all: 1870.00 euros"])
      expect(all).toContain(own);
    expect(m.left).toBe("");
  }, MS);

  it("stay in the body as the headings they are: a lesson a page, which counts as the pages do", async () => {
    const lesson = (n: number, line: string): string[] => [words(72, 60, `Lesson ${n}`, "B 17"), ...text(100, line)];
    const m = await made([
      lesson(1, "The oars are carried down before the boat."),
      lesson(2, "The boat is held by two while the third steps in."),
      lesson(3, "Nobody stands up in the middle of the river."),
    ]);
    expect(m.lines.filter((l) => l.includes("Lesson"))).toEqual(["Heading1: Lesson 1", "Heading1: Lesson 2", "Heading1: Lesson 3"]);
    expect(m.left).toBe("");
  }, MS);

  it("stay where the running head above them and the page number below them do not", async () => {
    const week = (page: number, n: number, sum: string): string[] => [
      words(72, 40, "The boathouse book"),
      ...text(66, `Tide table ${n}`),
      ...text(110, `The water stood ${page} hands under the mark on the first day.`),
      ...text(720, `Brought on: ${sum}`),
      words(300, 750, String(page)),
    ];
    const m = await made([week(1, 21, "3410.25"), week(2, 22, "3987.25"), week(3, 23, "4564.25")]);
    const all = m.lines.join(" ");
    for (const own of ["Tide table 21", "Tide table 22", "Tide table 23", "on: 3410.25", "on: 3987.25", "on: 4564.25"])
      expect(all).toContain(own);
    expect(all).not.toContain("The boathouse book");
    expect(m.heads).toContain('"The boathouse book"');
    expect(m.heads).toContain('page numbers, fields Word counts ("1")');
    expect(m.left).toBe("");
  }, MS);
});

describe("words near a page's edge", () => {
  it("stay where a page's number is part of a sentence, though it steps with the pages", async () => {
    const page = (n: number): string[] => [
      ...text(60, `On page ${n} of the book the boat is drawn as it was.`),
      ...text(120, `Plate ${n} shows her under sail, and the one after it her keel.`),
    ];
    const m = await made([page(1), page(2), page(3)]);
    const all = m.lines.join(" ");
    for (const n of [1, 2, 3]) expect(all).toContain(`On page ${n} of the book the boat is drawn as it was.`);
    expect(m.left).toBe("");
  }, MS);

  it("are left out and named where they run up the side of every page, and leave the margin as it is", async () => {
    const page = (line: string): string[] => [
      ...text(80, line, "and the rest of it goes on under that, one short line", "after the other, until the page is done with them."),
      turned(590, 500, 90, "Sheet QW 14, second printing", "F 7"),
    ];
    const pages = [page("The first page is about the oars"), page("The next is about the sail"), page("The last is about the rope")];
    const m = await made(pages);
    expect(m.lines.join(" ")).not.toContain("QW 14");
    expect(m.left).toContain('"Sheet QW 14, second printing"');
    expect(m.margins).toContain("72 pt right");
  }, MS);
});

describe("a number alone at the head or foot of a page", () => {
  it("stays in the body where it is not the page's: a year for a title, a count in the last line", async () => {
    const m = await made([
      [
        words(72, 72, "2031", "B 22"),
        ...text(110, "The number of times the ferry crossed this year stands at the foot of the page."),
        ...text(740, "412"),
      ],
    ]);
    expect(m.lines.map((l) => l.replace(/^\w+: /u, "")).filter((l) => /^\d+$/u.test(l))).toEqual(["2031", "412"]);
    expect(m.left).toBe("");
  }, MS);
});
