// ao new <file.docx> --from <file.pdf>: the words a PDF repeats at the head and foot of its pages, and its page numbers,
// are the Word file's header and footer, once, the number a field that Word counts; the first page, the even pages and
// a chapter's pages have their own where the PDF's do; and a line that only stands near a page's top stays in the body.
// The pages are drawn by hand on Letter paper, 612 pt by 792.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, rule, words } from "./testing/drawn-pdf.ts";
import { bodyLines, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterAll(removeCopies);
const MS = 120_000;

/** Words in 8 pt Helvetica that end at `x`, its letters as wide as a digit or less. */
const endingAt = (x: number, down: number, text: string): string =>
  words(x - [...text].reduce((w, c) => w + 8 * (({ " ": 0.278, f: 0.278, t: 0.278, r: 0.333, S: 0.667, T: 0.611, i: 0.222, c: 0.5, s: 0.5 } as Record<string, number>)[c] ?? 0.556), 0), down, text, "F 8");

const SAID = [
  "the first of the boats was out before the mist had gone from the water",
  "nobody had slept well and the oars were left where they had been put down",
  "it was the kind of morning when the far bank is only a line of grey",
  "two of them went up to the road to see whether the cart had come",
  "the bread was still warm and they ate it standing in the doorway",
  "a bell rang somewhere up the valley and was not answered",
];

/** A page's body from `down`: `n` paragraphs of two lines, none alike on any two pages. */
const body = (page: number, down: number, n: number): string[] =>
  Array.from({ length: n }, (_, k) => {
    const said = SAID[(page + k) % SAID.length] ?? "";
    return [
      words(72, down + 40 * k, `Day ${10 * page + k}: ${said},`, "F 11"),
      words(72, down + 14 + 40 * k, "as the book tells it on the leaf for that day.", "F 11"),
    ];
  }).flat();

interface Made {
  readonly docx: string;
  /** header-footer.md without its anchors. */
  readonly heads: string[];
  readonly text: string;
  readonly said: string;
  readonly end: string;
}

function shown(docx: string): Pick<Made, "heads" | "text" | "end"> {
  const file = readFileSync(join(`${docx}.ao`, "header-footer.md"), "utf8");
  const lines = bodyLines(docx);
  return {
    heads: file.split("\n").filter((l) => /^\{/u.test(l)).map((l) => l.replace(/^\{\w+\} /u, "").trim()),
    text: lines.join("\n"),
    end: lines.find((l) => l.includes("⟦end of the document⟧")) ?? "",
  };
}

async function made(pages: readonly (readonly string[])[]): Promise<Made> {
  const pdf = written("drawn.pdf", drawnPdf(pages));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return { docx, ...shown(docx), said: out.text.split("\n\n")[0] ?? "" };
}

describe("a report whose first page has a title and no running head", () => {
  const pages = [1, 2, 3, 4].map((p) => [
    ...(p === 1
      ? [words(72, 90, "The landing in winter", "B 20"), ...body(p, 130, 8)]
      : [words(72, 40, "The landing in winter", "F 8"), endingAt(540, 40, "Second draft"), rule(72, 46, 540, 46), ...body(p, 90, p === 4 ? 3 : 14)]),
    words(72, 760, "Kept by those who row", "F 8"),
    words(500, 760, `Page ${p} of 4`, "F 8"),
  ]);

  it("has them in a header of the other pages, over the rule the PDF draws, and the number and the count as fields", async () => {
    const m = await made(pages);
    expect(m.heads.map((l) => l.replace(/ · tabs [^\]]*/u, ""))).toEqual([
      "[section 1 · header · bottom rule in 000000] The landing in winter⇥⇥Second draft",
      "[section 1 · first-page header]",
      '[section 1 · footer] Kept by those who row⇥⇥Page ⟦field PAGE: "1"⟧ of ⟦field NUMPAGES: "4"⟧',
      '[section 1 · first-page footer] Kept by those who row⇥⇥Page ⟦field PAGE: "1"⟧ of ⟦field NUMPAGES: "4"⟧',
    ]);
    expect(m.end).toContain("different first page");
    expect(m.text.match(/The landing in winter/gu)).toHaveLength(1);
    for (const gone of ["Second draft", "Kept by those", "Page "]) expect(m.text).not.toContain(gone);
    expect(m.said).toContain(
      `The running heads and feet are the Word file's header and footer, once each: "The landing in winter", "Second draft", "Kept by those who row" and page numbers, fields Word counts ("Page 1 of 4"); the first page has its own.`,
    );
  }, MS);

  it("takes a change to the head once for all its pages", async () => {
    const { docx } = await made(pages);
    const file = join(`${docx}.ao`, "header-footer.md");
    writeFileSync(file, readFileSync(file, "utf8").replace("Second draft", "Third draft"));
    const saved = await runAo(["save", docx], { PATH: "" });
    expect(saved.exit, saved.text).toBe(0);
    expect(shown(docx).heads[0]).toContain("The landing in winter⇥⇥Third draft");
  }, MS);
});

it("a book whose heads and numbers stand at the outer side has a header and a footer for its even pages", async () => {
  const m = await made(
    [1, 2, 3, 4, 5, 6].map((p) => [
      ...(p % 2 === 0 ? [words(72, 40, "Quillet", "F 8"), words(72, 760, String(p), "F 8")] : [endingAt(540, 40, "Tides"), endingAt(540, 760, String(p))]),
      ...body(p, 90, 14),
    ]),
  );
  expect(m.heads.map((l) => l.replace(/ · (?:right-aligned|tabs [^\]]*|right indent [^\]]*)/gu, "").replace("⇥", ""))).toEqual([
    "[section 1 · header] Tides",
    "[section 1 · even-page header] Quillet",
    '[section 1 · footer] ⟦field PAGE: "1"⟧',
    '[section 1 · even-page footer] ⟦field PAGE: "2"⟧',
  ]);
  expect(mainXml(m.docx, "word/settings.xml")).toContain("<w:evenAndOddHeaders/>");
}, MS);

it("chapters that name themselves at the head of their pages are sections with a header each, the count going on", async () => {
  const chapter = (first: number, name: string): string[][] =>
    [0, 1, 2].map((k) => [
      ...(k === 0 ? [words(72, 90, name, "B 16")] : [words(72, 40, name, "F 8")]),
      ...body(first + k, k === 0 ? 120 : 90, k === 2 ? 4 : 13),
      words(303, 760, String(first + k), "F 8"),
    ]);
  const m = await made([...chapter(1, "Of the north bank"), ...chapter(4, "Of the mill pool")]);
  expect(m.heads.filter((l) => l.includes(" header"))).toEqual([
    "[section 1 · header] Of the north bank",
    "[sections 1, 2 · first-page header]",
    "[section 2 · header] Of the mill pool",
  ]);
  expect(m.heads.filter((l) => l.includes(" footer]") || l.includes(" footer ·"))).toHaveLength(2);
  expect(m.text).toContain("⟦section break · next page⟧");
  expect(`${m.text}`).not.toContain("page numbers from");
}, MS);

it("a cover with no number and a page 1 after it: the count starts at 0, and a count of pages the file has not is typed", async () => {
  const m = await made([
    [words(72, 300, "The landing book", "B 24")],
    ...[1, 2, 3].map((p) => [...body(p, 90, 14), words(296, 760, `${p} of 3`, "F 8")]),
  ]);
  expect(m.heads.map((l) => l.replace(/ · (?:centered|tabs [^\]]*)/u, "").replace("⇥", ""))).toEqual([
    '[section 1 · footer] ⟦field PAGE: "1"⟧ of 3',
    "[section 1 · first-page footer]",
  ]);
  expect(m.end).toContain("different first page");
  expect(m.end).toContain("page numbers from 0");
  expect(m.said).toContain('The count "of 3" beside the page number is typed: it is not the number of pages the PDF has.');
}, MS);

it("first pages numbered in roman numerals and pages that count again from 1 are two sections", async () => {
  const m = await made([
    [words(72, 300, "The landing book", "B 24")],
    [words(72, 90, "To the reader", "B 16"), ...body(2, 120, 4), words(303, 760, "ii", "F 8")],
    [words(72, 90, "With thanks", "B 16"), ...body(3, 120, 4), words(303, 760, "iii", "F 8")],
    ...[1, 2, 3, 4].map((p) => [...(p === 1 ? [words(72, 90, "The north bank", "B 16")] : []), ...body(p + 3, 120, 13), words(303, 760, String(p), "F 8")]),
  ]);
  const footers = m.heads.map((l) => l.replace(/ · (?:centered|tabs [^\]]*)/u, "").replace("⇥", ""));
  // One footer: how a number is written, and where the count starts, is each section's own.
  expect(footers).toEqual(['[sections 1, 2 · footer] ⟦field PAGE: "ii"⟧', "[section 1 · first-page footer]"]);
  expect(m.end).toContain("page numbers from 1");
  expect(mainXml(m.docx)).toContain('<w:pgNumType w:fmt="lowerRoman"/>');
}, MS);

it("the lines three copies of a letter share near their foot, and one page's heading near its top, stay in the body", async () => {
  const letter = (who: string): string[] => [
    words(72, 60, `For ${who}`, "B 14"),
    ...["The boats go into the shed on the last day of the month.", "Please bring your oars, and the key if you have one."].map((l, k) => words(72, 640 + 14 * k, l, "F 11")),
    ...["There will be soup.", "Come by the lower path, as the upper one is shut."].map((l, k) => words(72, 690 + 14 * k, l, "F 11")),
  ];
  const m = await made([letter("Dorrin"), letter("Tansley"), letter("Marrable")]);
  expect(m.heads).toEqual([]);
  expect(m.text.match(/There will be soup\./gu)).toHaveLength(3);
  for (const who of ["Dorrin", "Tansley", "Marrable"]) expect(m.text).toContain(`For ${who}`);
}, MS);

it("a head close over a table that goes on from page to page is a header, and the table is one", async () => {
  const XS = [72, 192, 312, 432];
  const page = (p: number): string[] => {
    const rows = Array.from({ length: 41 }, (_, k) => [k % 2 === 0 ? "Lower bank" : "Upper bank", String(41 * p + k + 1), "the miller"]);
    return [
      words(76, 46, "The boards by number", "F 11"),
      ...Array.from({ length: rows.length + 1 }, (_, k) => rule(72, 73 + 16 * k, 432, 73 + 16 * k)),
      ...XS.map((x) => rule(x, 73, x, 73 + 16 * rows.length)),
      ...rows.flatMap((r, k) => r.map((t, j) => words((XS[j] ?? 0) + 4, 84 + 16 * k, t, "F 11"))),
    ];
  };
  const m = await made([page(0), page(1), page(2)]);
  expect(m.heads).toEqual(["[section 1 · header] The boards by number"]);
  expect(m.text).not.toContain("The boards by number");
  expect(m.text.match(/⟦table · \d+ rows/gu)).toEqual(["⟦table · 123 rows"]);
}, MS);

it("a small line where the other pages have their head is the first page's own header", async () => {
  const m = await made([
    [words(72, 40, "The mill, by the lower bank", "F 8"), words(72, 90, "The landing in winter", "B 20"), ...body(1, 130, 13)],
    ...[2, 3].map((p) => [words(72, 40, "The landing in winter", "F 8"), ...body(p, 90, 14)]),
  ]);
  expect(m.heads).toEqual(["[section 1 · header] The landing in winter", "[section 1 · first-page header] The mill, by the lower bank"]);
  expect(m.text).not.toContain("The mill, by the lower bank");
}, MS);
