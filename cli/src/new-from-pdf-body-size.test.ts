// ao new <file.docx> --from <file.pdf>: the text round a table that holds most of a document's letters in a smaller
// size is body text, its lines paragraphs and items and its bold words bold, and a title over such a table stays one;
// the table keeps its own size, in a style of its cells. Drawn by hand.
import { readFileSync } from "node:fs";
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, rule, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterAll(removeCopies);
const MS = 120_000;

const XS = [72, 200, 290, 520];

/** A grid from `top` down: a head row and sixteen rows of 9 pt type, 16 pt each. */
function grid(top: number): string[] {
  const rows = [
    ["Stretch", "Boards", "State of the boards in the spring"],
    ...Array.from({ length: 16 }, (_, k) => [`Lock to bridge ${k + 1}`, String(20 + k), "sound and dry when it was walked"]),
  ];
  const foot = top + 16 * rows.length;
  return [
    ...Array.from({ length: rows.length + 1 }, (_, k) => rule(72, top + 16 * k, 520, top + 16 * k)),
    ...XS.map((x) => rule(x, top, x, foot)),
    ...rows.flatMap((r, k) => r.map((t, j) => words((XS[j] ?? 0) + 4, top + 16 * k + 11, t, k === 0 ? "B 9" : "F 9"))),
  ];
}

/** The Word file made from a page of these operators, open in its folder. */
async function madeOf(ops: readonly string[]): Promise<string> {
  const pdf = written("boards.pdf", drawnPdf([ops]));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return docx;
}

/** The body's lines but its table's, without their anchors, of the Word file made from a page of these operators. */
async function linesOf(ops: readonly string[]): Promise<string[]> {
  const lines = readFileSync(`${await madeOf(ops)}.ao/body.md`, "utf8").split("\n");
  return lines.filter((l) => l !== "" && !l.includes("|") && !l.includes("⟦")).map((l) => l.replace(/^\{\w+\} /u, ""));
}

/** A line without what its [ ] says of its spacing. */
const bare = (l: string): string => l.replace(/^\[[^\]]*\] /u, "");

it("text set larger than the table that holds most of the letters is text, its headings alone headings", async () => {
  const lines = await linesOf([
    words(72, 80, "Counting the boards", "B 15"),
    words(72, 110, "Each stretch is", "F 12"),
    words(156, 110, "walked twice", "B 12"),
    words(234, 110, "a year.", "F 12"),
    ...grid(130),
    words(72, 430, "What is left over", "B 15"),
    words(72, 460, "The boards that are left go back to the shed.", "F 12"),
  ]);
  expect(lines.map(bare)).toEqual([
    "# Counting the boards",
    "Each stretch is **walked twice** a year.",
    "# What is left over",
    "The boards that are left go back to the shed.",
  ]);
}, MS);

it("a title alone over such a table is a title", async () => {
  const lines = await linesOf([words(72, 80, "Boards laid this spring", "F 18"), ...grid(130)]);
  expect(lines[0]).toMatch(/^\[Title\b[^\]]*\] Boards laid this spring$/u);
}, MS);

/** The styles of the paragraphs in the file's tables, null for body text's, and the size styles.md gives a style. */
function cellsOf(docx: string): { readonly styles: (string | null)[]; readonly sizeOf: (name: string) => string | undefined } {
  const paragraphs = [...mainXml(docx).matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/gu)].flatMap((t) => t[0].match(/<w:p[ >][\s\S]*?<\/w:p>/gu) ?? []);
  const rows = readFileSync(`${docx}.ao/styles.md`, "utf8");
  return {
    styles: [...new Set(paragraphs.map((p) => /<w:pStyle w:val="([^"]*)"/u.exec(p)?.[1] ?? null))],
    sizeOf: (name) => new RegExp(`${name}\\S* +(?:Normal · )?\\S+ ([\\d.]+)`, "u").exec(rows)?.[1],
  };
}

it("a table set smaller than the text keeps its size, in one style a person can change", async () => {
  const docx = await madeOf([words(72, 80, "Each stretch is walked twice a year, and once more after a flood.", "F 12"), ...grid(130)]);
  const { styles, sizeOf } = cellsOf(docx);
  expect(styles).toEqual(["TableText"]);
  expect(sizeOf("\\[Table Text\\]")).toBe("9");
  expect(sizeOf("no marker")).toBe("12");
}, MS);

it("a table set as the text is has body text's style", async () => {
  const docx = await madeOf([words(72, 80, "Each stretch is walked twice a year, and once more after a flood.", "F 9"), ...grid(130)]);
  expect(cellsOf(docx).styles).toEqual([null]);
}, MS);
