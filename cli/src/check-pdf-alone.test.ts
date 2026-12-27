// ao check on a PDF nobody knows the old one of: what is wrong in it by itself, and nothing of what its maker meant: a
// frame painted round the page, the words under a mended label, a bold made by printing twice, a watermark, a blank
// page of a book.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

async function findings(...pages: readonly (readonly string[])[]): Promise<string[]> {
  const { text } = await runAo(["check", written("Mere survey.pdf", drawnPdf(pages))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const DAY = words(72, 100, "The mooring is free from 4 May 2027.");
const FEE = words(72, 130, "The fee is 85 pounds a season.");

it("says of a page's new head that its words run into the one beside it, and names the old one only where it still stands there", async () => {
  const [club, old, head] = [words(200, 60, "Heron Rowers yearbook"), words(360, 60, "OARS AND BOATS"), "BOATS AND THEIR BERTHS"];
  const page = (...heads: readonly string[]): string => written("Mere yearbook.pdf", drawnPdf([[club, ...heads, DAY]]));
  const said = async (...heads: readonly string[]): Promise<string> => (await runAo(["check", page(...heads), "--against", page(old)], { PATH: "" })).text;
  expect(await said(words(290, 60, head))).toMatch(/^- page 1: the words of "Heron Rowers .*" are printed over one another\./mu);
  expect(await said(old, words(350, 60, head))).toMatch(/^- page 1: other words are printed over "OARS AND BOATS"\./mu);
});

describe("ao check on a PDF with no older one", () => {
  it("names words that run into others, words under a white box, and a page left empty", async () => {
    expect(await findings([DAY, FEE, words(150, 130, "Soundings by the ferry")])).toEqual([expect.stringMatching(/^- page 1: the words of ".*" are printed over one another\. Move one of the two clear of the other/u)]);
    expect(await findings([DAY, FEE, words(90, 126, "Paid by the harbour office in April")])).toEqual([
      expect.stringMatching(/^- page 1: "(?:Paid by the harbour office in April|The fee is 85 pounds a season\.)" is printed over "(?:The fee is|Paid by)/u),
    ]);
    expect(await findings([DAY, FEE, "q 1 g 70 685 300 16 re f Q", words(72, 100, "It is free from 11 May 2027.")])).toEqual([expect.stringContaining("lies under what is drawn over it, where anyone can copy it out")]);
    expect(await findings([DAY, FEE], [])).toEqual(["- page 2: it is empty. Take the page out, or say in your reply why it is empty."]);
  });

  it("names a chart's labels whose ends run into the next one's, and none that only stand close", async () => {
    const quarters = ["January to March", "April to June quarter", "July to September", "October to December"];
    const labels = (...at: readonly number[]): string[] => quarters.map((q, k) => words(at[k] ?? 0, 500, q));
    expect(await findings([DAY, ...labels(72, 138, 220, 288)])).toEqual([
      expect.stringMatching(/^- page 1: the words "January to Mar.*" run into one another\. Give each its own room: turn a chart's labels, or set them on two lines\.$/u),
    ]);
    expect(await findings([DAY, ...labels(72, 150, 250, 335)])).toEqual([]);
  });

  it("reads on past a drawing that the file names and does not hold", async () => {
    const page = { lines: ["The mooring is free from 4 May 2027."], draw: "q /Fm1 Do Q", resources: " /XObject << /Fm1 6 0 R >>" };
    const { text } = await runAo(["check", written("Mere survey.pdf", textPdf([page], "", ["<< /Type /XObject /Sub#74ype /Form /BBox [0 0 9 9] >>"]))], { PATH: "" });
    expect(text).toBe("Mere survey.pdf: nothing to mend found.");
  });

  it("reads a page with letters whose typeface names them by numbers that are none", async () => {
    // Letters of one to four bytes, as UTF-8 writes them, the one drawn of four.
    const table = (type: number, map: string): string =>
      `/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapName /Mere def /CMapType ${type} def\n4 begincodespacerange <00> <7F> <C080> <DFBF> <E08080> <EFBFBF> <F0808080> <F7BFBFBF> endcodespacerange\n${map}\nendcmap end end`;
    const face = [
      "<< /Type /Font /Sub#74ype /Type0 /BaseFont /Quoit /Encoding 7 0 R /DescendantFonts [8 0 R] /ToUnicode 9 0 R >>",
      stream("/Type /CMap /CMapName /Mere", table(1, "1 begincidchar <F0A8A780> 34 endcidchar")),
      "<< /Type /Font /Sub#74ype /CIDFontType2 /BaseFont /Quoit /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 500 >>",
      stream("", table(2, "1 beginbfchar <F0A8A780> <D862DDC0> endbfchar")),
      stream("/Type /XObject /Sub#74ype /Form /BBox [0 0 612 792] /Resources << /Font << /U 6 0 R >> >>", "BT /U 12 Tf 72 500 Td <F0A8A780F0A8A780> Tj ET"),
    ];
    const page = { lines: ["The mooring is free from 4 May 2027."], draw: "/Mark Do", resources: " /XObject << /Mark 10 0 R >>" };
    const { text } = await runAo(["check", written("Mere survey.pdf", textPdf([page], "", face))], { PATH: "" });
    expect(text).toBe("Mere survey.pdf: nothing to mend found.");
  });

  it("says in one line that words lie under what is drawn over them, one on a page or several", async () => {
    const box = (y: number): string => `q 1 g 70 ${785 - y} 300 16 re f Q`;
    expect(await findings([DAY, FEE, box(100), box(130)], [DAY, words(72, 160, "Boats lie bottom up."), box(100)])).toEqual([
      '- page 1: "The mooring is free from 4 May…" and "The fee is 85 pounds a season." lie under what is drawn over them, where anyone can copy them out. Take the words themselves out of the page if nobody is to read them; if they are to be read, set what covers them behind them. 1 more like it: page 2.',
    ]);
  });

  it("says nothing of a frame painted round the words, which takes the box of the whole page", async () => {
    // Its outside and its inside, filled by the even-odd rule: the page's margins alone.
    expect(await findings([DAY, FEE, "q 1 g 0 0 612 792 re 60 60 492 672 re f* Q"])).toEqual([]);
  });

  it("says nothing of a label mended by a box and the same words on it, or of a letter or two under one", async () => {
    expect(await findings([DAY, FEE, "q 1 g 70 685 300 16 re f Q", DAY])).toEqual([]);
    expect(await findings([DAY, FEE, words(72, 200, "Con."), "q 1 g 70 585 60 16 re f Q"])).toEqual([]);
  });

  it("says nothing of bold made by printing twice, a formula's stacked signs, or a watermark under the words", async () => {
    expect(await findings([DAY, FEE, words(72.4, 130, "The fee is 85 pounds a season.")])).toEqual([]);
    expect(await findings([DAY, words(100, 140, "a + b", "F 9"), words(100, 146, "n", "F 6"), words(101, 134, "k", "F 6")])).toEqual([]);
    expect(await findings([`0.88 g ${words(80, 134, "DRAFT", "B 90")} 0 g`, DAY, FEE])).toEqual([]);
  });

  it("leaves a book's blank page", async () => {
    expect(await findings(...Array.from({ length: 14 }, (_, k) => (k === 1 ? [] : [DAY, words(72, 300, `Leaf ${k + 1}`)])))).toEqual([]);
  });
});
