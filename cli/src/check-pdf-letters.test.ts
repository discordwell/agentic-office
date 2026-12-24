// ao check on letters that are drawn otherwise than one after the other, each by its own shape: the brace under a
// formula, a square that is a square.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { textPdf } from "./testing/page-files.ts";
import { stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** What ao check says of a page that draws `draw` under a line of words, with `more` in its resources and `objects`, the first of them number 6. */
async function findings(draw: string, more = "", objects: readonly string[] = [], lines: readonly string[] = ["Notes for the crew"]): Promise<string[]> {
  const { text } = await runAo(["check", written("Crew notes.pdf", textPdf([{ lines, draw, resources: ` ${more}` }], "", objects))], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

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
});
