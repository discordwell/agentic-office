// ao new <file.docx> --from <file.pdf>: a table's look in the Word file is the PDF's. ledger.pdf and its tagged drawing
// (testing/from-pdf) draw a table with no rules, its head row filled light green cell by cell, its columns 206, 51.5,
// 51.5 and 51.5 pt wide (the fills' sides), 2 pt from each side to the words, and a bold total row. Two tables drawn
// here by hand, of a list of gear, draw the same rows: one ruled in black, its columns 158, 100 and 100 pt between the
// rules and its words 4 pt in from them; one with no rules, as wide as its words. Neither fills its head row.
import { describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, written } from "./testing/files.ts";
import { fromPdfFixture } from "./testing/from-pdf.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { mainXml } from "./testing/word.ts";

const MS = 120_000;

/** The first table of a Word file's main part: its columns' widths in points, its borders, cell margins and rows. */
function firstTable(xml: string) {
  const table = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(xml)?.[0] ?? "";
  const twips = (s: string | undefined): number => Number(s ?? "NaN") / 20;
  const widths = [...table.matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].map((m) => twips(m[1]));
  const borders = /<w:tblBorders>([\s\S]*?)<\/w:tblBorders>/u.exec(table)?.[1] ?? "";
  const sides = [...borders.matchAll(/<w:(\w+) w:val="(\w+)"/gu)].map((m) => `${m[1]} ${m[2]}`);
  const margin = /<w:tblCellMar>[\s\S]*?<w:left w:w="(\d+)"/u.exec(table)?.[1];
  const style = /<w:tblStyle w:val="([^"]+)"\/>/u.exec(table)?.[1] ?? null;
  // A row in Word is its least height and its cells' margins above and below together.
  const above = (side: string): number =>
    twips(new RegExp(`<w:tblCellMar>[\\s\\S]*?<w:${side} w:w="(\\d+)"`, "u").exec(table)?.[1] ?? "0");
  const room = above("top") + above("bottom");
  const heights = [...table.matchAll(/<w:trHeight w:val="(\d+)" w:hRule="(\w+)"\/>/gu)].map((m) => `${m[2]} ${twips(m[1]) + room}`);
  const rows = [...table.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((r) =>
    [...r[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((c) => /<w:shd [^>]*w:fill="(\w+)"/u.exec(c[0])?.[1] ?? null),
  );
  return { widths, sides, margin: margin === undefined ? null : twips(margin), style, fills: rows, heights };
}

const near = (got: readonly number[], want: readonly number[], by: number): boolean =>
  got.length === want.length && got.every((g, k) => Math.abs(g - (want[k] ?? 0)) <= by);

async function made(pdf: string, docx: string): Promise<{ body: string[]; xml: string }> {
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return { body: bodyLines(docx), xml: mainXml(docx) };
}

describe.each(["ledger.pdf", "ledger-tagged.pdf"])("%s: a table with no rules and a filled head row", (name) => {
  it("is as the PDF draws it: its widths and margins, no lines, the head row's fill alone, the total bold", async () => {
    const { pdf, docx } = fromPdfFixture(name);
    const { body, xml } = await made(pdf, docx);
    const t = firstTable(xml);
    expect(t.widths, JSON.stringify(t.widths)).toSatisfy((w: number[]) => near(w, [206, 51.5, 51.5, 51.5], 1));
    expect(t.sides).toEqual(["top nil", "left nil", "bottom nil", "right nil", "insideH nil", "insideV nil"]);
    expect(t.margin).toBeGreaterThanOrEqual(1.5);
    expect(t.margin).toBeLessThanOrEqual(2.5);
    expect(t.fills[0]).toEqual(["E2EFDA", "E2EFDA", "E2EFDA", "E2EFDA"]);
    expect(t.fills.slice(1).flat().filter((f) => f !== null)).toEqual([]);
    expect(body.some((l) => /\| \*\*Total\*\* \| (?:\[right-aligned\] )?\*\*18,417\.00\*\* \|/u.test(l))).toBe(true);
  }, MS);
});

/** Helvetica's widths, in thousandths of its size, of the signs the figures and bold heads use. */
const WIDTHS: Readonly<Record<string, number>> = { ".": 278, C: 722, o: 611, u: 611, n: 611, t: 333, s: 556 };
const width = (text: string, size: number): number =>
  [...text].reduce((a, c) => a + (/\d/u.test(c) ? 556 : (WIDTHS[c] ?? 556)), 0) * (size / 1000);

/**
 * A Letter page with a list of gear in a table, ruled in black or not: its costs and their head set right, its counts
 * and theirs set right too, or centred in their column; or both columns left, their heads alone or all of their cells.
 * Its head and its total are bold, or `plain`.
 */
function gear(
  ruled: boolean,
  counts: "right" | "centred" | "left" | "heads left" = "right",
  plain = false,
): Uint8Array {
  const edges = [72, 230, 330, 430];
  const rows = [
    ["Gear", "Count", "Cost"],
    ["Groundsheet, two by three", "2", "31.50"],
    ["Pegs", "40", "6.00"],
    ["Mallet", "1", "12.75"],
    ["Twine", "3", "4.20"],
    ["Total", "46", "54.45"],
  ];
  const ops = ["BT /F 16 Tf 72 740 Td (The gear for the walk) Tj ET"];
  rows.forEach((cells, r) => {
    const top = 700 - r * 18;
    const bold = !plain && (r === 0 || r === rows.length - 1);
    if (ruled) ops.push(`q 0.5 w 0 G 72 ${top - 18} 358 18 re S Q`);
    cells.forEach((text, c) => {
      const [left, right] = [edges[c] ?? 0, edges[c + 1] ?? 0];
      const x =
        c === 0 || counts === "left" || (counts === "heads left" && r === 0)
          ? left + 4
          : c === 1 && counts === "centred"
            ? (left + right - width(text, 10)) / 2
            : right - 4 - width(text, 10);
      ops.push(`BT /${bold ? "B" : "F"} 10 Tf ${x.toFixed(2)} ${top - 13} Td (${text}) Tj ET`);
    });
  });
  if (ruled) for (const x of edges.slice(1, -1)) ops.push(`q 0.5 w 0 G ${x} ${700 - rows.length * 18} m ${x} 700 l S Q`);
  ops.push("BT /F 10 Tf 72 560 Td (The pegs go back in their bag once counted.) Tj ET");
  const font = (base: string): string =>
    `<< /Type /Font /Sub#74ype /Type1 /BaseFont /${base} /Encoding /WinAnsiEncoding >>`;
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R /B 6 0 R >> >> >>",
    stream("", ops.join("\n")),
    font("Helvetica"),
    // Helvetica's bold face, its name's B written as the PDF's #42.
    font("Helvetica-#42old"),
  ]);
}

describe("a table drawn by hand, its head row not filled", () => {
  it.each([true, false])("its head and its total in plain letters stay plain, ruled %s", async (ruled) => {
    const pdf = written("gear-plain.pdf", gear(ruled, "right", true));
    const { xml } = await made(pdf, pdf.replace(/\.pdf$/u, ".docx"));
    const table = /<w:tbl>.*<\/w:tbl>/su.exec(xml)?.[0] ?? "";
    expect(table).toContain("Total");
    expect(table).not.toMatch(/<w:b(?: [^>]*)?\/>/u);
    expect(firstTable(xml).fills.flat().filter((f) => f !== null && f !== "auto")).toEqual([]);
  }, MS);

  it("ruled in black: Word's Table Grid, its columns as wide as between the rules, its words 4 pt in", async () => {
    const pdf = written("gear-ruled.pdf", gear(true));
    const { body, xml } = await made(pdf, pdf.replace(/\.pdf$/u, ".docx"));
    const t = firstTable(xml);
    expect(body.find((l) => l.includes("⟦table")) ?? "").toMatch(/⟦table · 6 rows × 3 columns · header row · Table Grid⟧/u);
    expect(t.style).toBe("TableGrid");
    expect(t.widths, JSON.stringify(t.widths)).toSatisfy((w: number[]) => near(w, [158, 100, 100], 1));
    expect(t.margin).toBeGreaterThanOrEqual(3.5);
    expect(t.margin).toBeLessThanOrEqual(4.5);
    expect(t.fills.flat().filter((f) => f !== null && f !== "auto")).toEqual([]);
  }, MS);

  it("with no rules: no lines, no fill, and as wide as its words and their margins, not the page's text", async () => {
    const pdf = written("gear-open.pdf", gear(false));
    const { body, xml } = await made(pdf, pdf.replace(/\.pdf$/u, ".docx"));
    const t = firstTable(xml);
    expect(body.find((l) => l.includes("⟦table")) ?? "").toMatch(/⟦table · 6 rows × 3 columns · header row/u);
    expect(t.sides).toEqual(["top nil", "left nil", "bottom nil", "right nil", "insideH nil", "insideV nil"]);
    expect(t.fills.flat().filter((f) => f !== null && f !== "auto")).toEqual([]);
    // Its words run from 76 pt to 426 pt across the page; Word's own margins, 5.4 pt a side, go beside them.
    const total = t.widths.reduce((a, b) => a + b, 0);
    expect(total, JSON.stringify(t.widths)).toBeGreaterThanOrEqual(355);
    expect(total, JSON.stringify(t.widths)).toBeLessThanOrEqual(366);
  }, MS);
});

/** Each cell's alignment in the file's first table, row by row: its first paragraph's w:jc, or "" for none. */
const aligns = (xml: string): string[][] =>
  [...(/<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(xml)?.[0] ?? "").matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((r) =>
    [...r[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((c) => /<w:jc w:val="(\w+)"\/>/u.exec(c[0])?.[1] ?? ""),
  );

describe.each([true, false])("a table drawn by hand, ruled %s, its counts centred", (ruled) => {
  it("centres the counts and their head, as the PDF does, and sets the costs right", async () => {
    const pdf = written(`gear-${ruled ? "ruled" : "open"}-centred.pdf`, gear(ruled, "centred"));
    const { xml } = await made(pdf, pdf.replace(/\.pdf$/u, ".docx"));
    expect(aligns(xml)).toEqual(Array.from({ length: 6 }, () => ["", "center", "right"]));
  }, MS);
});

describe("a table drawn by hand, with figures", () => {
  it.each([
    ["left", true, ["", "", ""], ["", "", ""]],
    ["left", false, ["", "", ""], ["", "", ""]],
    ["heads left", true, ["", "", ""], ["", "right", "right"]],
    ["right", true, ["", "right", "right"], ["", "right", "right"]],
    ["right", false, ["", "right", "right"], ["", "right", "right"]],
  ] as const)("%s, ruled %s: each cell on the side the PDF sets it", async (how, ruled, head, row) => {
    const pdf = written(`gear-${ruled ? "ruled" : "open"}-sides.pdf`, gear(ruled, how));
    const { xml } = await made(pdf, pdf.replace(/\.pdf$/u, ".docx"));
    // Left is said by "left", or by nothing.
    expect(aligns(xml).map((r) => r.map((a) => (a === "left" ? "" : a)))).toEqual([head, ...Array.from({ length: 5 }, () => row)]);
  }, MS);
});

/** Every row's height rule and points, each within half a point of `points`. */
const atLeast = (heights: readonly string[], rows: number, points: number): boolean =>
  heights.length === rows &&
  heights.every((h) => h.startsWith("atLeast ") && Math.abs(Number(h.slice(8)) - points) <= 0.5);

describe("a table's rows as high as the PDF's", () => {
  it("ruled: as high as between two rules, 18 pt, at least", async () => {
    const pdf = written("gear-rows.pdf", gear(true));
    const t = firstTable((await made(pdf, pdf.replace(/\.pdf$/u, ".docx"))).xml);
    expect(t.heights, JSON.stringify(t.heights)).toSatisfy((h: string[]) => atLeast(h, 6, 18));
  }, MS);

  it("with no rules: as high as one line's row stands from the next, 18 pt, at least", async () => {
    const pdf = written("gear-rows-open.pdf", gear(false));
    const t = firstTable((await made(pdf, pdf.replace(/\.pdf$/u, ".docx"))).xml);
    expect(t.heights, JSON.stringify(t.heights)).toSatisfy((h: string[]) => atLeast(h, 6, 18));
  }, MS);

  it("the ledger: its rows of one line 21.6 pt high, its head row's fill as high", async () => {
    const { pdf, docx } = fromPdfFixture("ledger.pdf");
    const t = firstTable((await made(pdf, docx)).xml);
    expect(t.heights, JSON.stringify(t.heights)).toSatisfy((h: string[]) => atLeast(h, 38, 21.6));
  }, MS);
});
