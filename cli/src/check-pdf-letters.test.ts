// ao check on letters that are drawn otherwise than one after the other, each by its own shape: the brace under a
// formula, a joined sign of a typeface for code, a place where a long word may break, a square that is a square. And on
// a page with a blend of colours and no words, which the list of its drawing gives as white.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { madeFont } from "./testing/made-font.ts";
import { textPdf } from "./testing/page-files.ts";
import { stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** What ao check says of a page that draws `draw` under a line of words, with `more` in its resources and `objects`, the first of them number 6. */
async function findings(draw: string, more = "", objects: readonly string[] = [], lines: readonly string[] = ["Notes for the crew"]): Promise<string[]> {
  const { text } = await runAo(["check", written("Crew notes.pdf", textPdf([{ lines, draw, resources: ` ${more}` }], "", objects))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

const hex = (n: number): string => n.toString(16).padStart(4, "0");
const cmap = (rows: readonly string[], bytes: number): string =>
  `/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapName /Made def /CMapType 2 def\n1 begincodespacerange <${"00".repeat(bytes)}> <${"FF".repeat(bytes)}> endcodespacerange\n${rows.length} beginbfchar ${rows.join(" ")} endbfchar\nendcmap end end`;

describe("ao check on the letters of a formula", () => {
  /** Pieces of a brace, each over half of the one before. */
  const brace = "BT /F9 14 Tf 72 500 Td [(T) 400 (U) 400 (V) 400 (U) 400 (T) 400 (V) 400 (U)] TJ ET";
  const said = (name: string): Promise<string[]> => findings(brace, "/Font << /F1 5 0 R /F9 6 0 R >>", [`<< /Type /Font /Sub#74ype /Type1 /BaseFont /${name} /Encoding /WinAnsiEncoding >>`]);

  it("says nothing of a brace drawn by pieces that run into one another, and names words that do", async () => {
    expect(await said("ABCDEF+QuoitMath")).toEqual([]);
    expect(await said("ABCDEF+Quoit")).toEqual([expect.stringContaining("are printed over one another")]);
  });
});

describe("ao check on the letters of an italic typeface", () => {
  it("says nothing of an f or a y that hangs over the letters beside it, and names words printed over others", async () => {
    const file = (...lines: readonly string[]): string => {
      const draw = lines.map((l) => `BT /F9 12 Tf 72 500 Td (${l}) Tj ET`).join(" ");
      return written("Crew notes.pdf", textPdf([{ lines: ["Notes for the crew"], draw, resources: " /Font << /F1 5 0 R /F9 6 0 R >>" }], "", ["<< /Type /Font /Sub#74ype /Type1 /BaseFont /Times-Italic >>"]));
    };
    const said = async (now: string): Promise<string> => (await runAo(["check", now, "--against", file("The dues of the first year are paid in spring.")], { PATH: "" })).text;
    const fifth = "The specific dues of a fifth skiff are identified by its fifty oars.";
    expect(await said(file(fifth))).toContain("nothing to mend found");
    expect(await said(file("The dues of the first year are paid in spring.", fifth))).toContain("printed over");
  });
});

describe("ao check on black squares", () => {
  /** The letter n as a black square, in the typeface `name`. */
  const square = (name: string): string => `<< /Type /Font /Sub#74ype /Type1 /BaseFont /${name} /ToUnicode 7 0 R >>`;
  const said = (name: string, draw: string): Promise<string[]> => findings(draw, "/Font << /F1 5 0 R /F9 6 0 R >>", [square(name), stream("", cmap(["<6E> <25A0>"], 1))]);

  it("names those a script printed for letters its typeface has not, and none that are drawn as squares", async () => {
    const stood = `BT /F1 12 Tf 72 500 Td (Prze) Tj /F9 12 Tf (n) Tj /F1 12 Tf (d) Tj ET`;
    expect(await said("ZapfDingbats", stood)).toEqual([expect.stringContaining("Prze■d")]);
    const rated = `BT /F1 12 Tf 72 500 Td (Splicing ) Tj /F9 12 Tf (nnnn) Tj ET`;
    expect(await said("QuoitSymbol", rated)).toEqual([]);
  });

  it("takes full squares beside open ones for so many parts done, and names one amid the letters of a word there", async () => {
    const said = (draw: string): Promise<string[]> => findings(draw, "/Font << /F1 5 0 R /F9 6 0 R >>", [square("ZapfDingbats"), stream("", cmap(["<6E> <25A0>", "<6F> <274F>"], 1))]);
    const row = (y: number, name: string, squares: string, end = ""): string => `BT /F1 12 Tf 72 ${y} Td (${name}) Tj /F9 12 Tf (${squares}) Tj /F1 12 Tf (${end}) Tj ET`;
    const rated = `${row(500, "Splicing ", "nnno")} ${row(480, "Rowing ", "nnnn")}`;
    expect(await said(rated)).toEqual([]);
    expect(await said(`${rated} ${row(460, "Prze", "n", "d")}`)).toEqual([expect.stringContaining("Prze■d")]);
    expect(await said(row(480, "Rowing ", "nnnn"))).toEqual([expect.stringContaining("prints a box for each letter its font has not")]);
  });
});

describe("ao check on letters without a shape of their own", () => {
  const letters = "!=abc\u200b";
  /** Letters that the font has not, the last a sign that only its own typeface knows. */
  const LACKED = "\u0142\uf0ff";
  const said = (line: string, shapes: { readonly empty?: string; readonly back?: string; readonly boxed?: boolean }): Promise<string[]> => {
    const all = [...new Set([...letters, " "])].sort((a, b) => a.charCodeAt(0) - b.charCodeAt(0));
    const program = Buffer.from(madeFont({ family: "Quoit Code", letters, outlines: "truetype", ...shapes })).toString("latin1");
    // A letter the font lacks is written as its glyph 0, or by a number past its last.
    const codes = [...line].map((c) => hex(all.includes(c) ? all.indexOf(c) + 1 : LACKED.indexOf(c) + 200)).join("");
    return findings(`BT /F9 14 Tf 72 500 Td <${codes}> Tj ET`, "/Font << /F1 5 0 R /F9 6 0 R >>", [
      "<< /Type /Font /Sub#74ype /Type0 /BaseFont /ABCDEF+QuoitCode /Encoding /Identity-H /DescendantFonts [7 0 R] /ToUnicode 10 0 R >>",
      "<< /Type /Font /Sub#74ype /CIDFontType2 /BaseFont /ABCDEF+QuoitCode /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /CIDToGIDMap /Identity /DW 700 /FontDescriptor 8 0 R >>",
      "<< /Type /FontDescriptor /FontName /ABCDEF+QuoitCode /Flags 4 /FontBBox [-700 -120 1000 880] /ItalicAngle 0 /Ascent 880 /Descent -120 /CapHeight 700 /StemV 80 /FontFile2 9 0 R >>",
      stream(`/Length1 ${program.length}`, program),
      stream("", cmap([...all.map((c, k) => `<${hex(k + 1)}> <${hex(c.charCodeAt(0))}>`), ...[...LACKED].map((c, k) => `<${hex(k + 200)}> <${hex(c.charCodeAt(0))}>`)], 2)),
    ]);
  };

  it("says nothing of two signs joined to one, which the second draws over the place of the first", async () => {
    expect(await said("a != b", { empty: "!", back: "=" })).toEqual([]);
    expect(await said("a != b", { empty: "!" })).toEqual([expect.stringMatching(/^- page 1: "a != b" is blank in every reader/u)]);
  });

  it("says of letters that the font lacks what stands for them, a box or nothing, and passes over a box that is a bullet", async () => {
    expect(await said("ab\u0142c", { boxed: true })).toEqual([expect.stringMatching(/^- page 1: "ab\u0142c" shows empty boxes for letters: the font it is set in, QuoitCode, does not hold those letters\. Write/u)]);
    expect(await said("ab\u0142c", {})).toEqual([expect.stringContaining("is blank in every reader")]);
    expect(await said("\uf0ff abc", { boxed: true })).toEqual([]);
  });

  it("says nothing of a place where a word may break, which has none", async () => {
    expect(await said("ab\u200bc", { empty: "\u200b" })).toEqual([]);
    expect(await said("ab\u200bc", { empty: "\u200bc" })).toEqual([expect.stringContaining("is blank in every reader")]);
  });
});

describe("ao check on a page with no words", () => {
  const blend = "/Pattern << /P1 << /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 0 792] /Extend [true true] /Function << /FunctionType 2 /Domain [0 1] /C0 [0 0.2 0.4] /C1 [0.6 0.8 1] /N 1 >> >> >> >>";

  it("says that one is empty that has white shapes alone, and nothing of one a blend of colours fills", async () => {
    expect(await findings("/Pattern cs /P1 scn 0 0 612 792 re f", blend, [], [])).toEqual([]);
    expect(await findings("1 g 0 0 612 792 re f", blend, [], [])).toEqual([expect.stringContaining("it is empty")]);
  });
});
