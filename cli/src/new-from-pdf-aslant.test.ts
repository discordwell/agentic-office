// ao new <file.docx> --from <file.pdf>: words set aslant over the pages, as a watermark, are kept out of the lines they
// cross and named in the answer; and lines drawn closer together than their letters are high, as a slide's boxes over
// one another, still make a file. The pages are drawn by hand on Letter paper, 612 pt by 792.
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, turned, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { wordFactsOf } from "./testing/pdf-word.ts";

afterAll(removeCopies);
const MS = 120_000;

async function made(pages: readonly (readonly string[])[]): Promise<{ lines: string[]; answer: string[] }> {
  const pdf = written("drawn.pdf", drawnPdf(pages));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return { lines: wordFactsOf(docx).paragraphs.map((p) => p.text), answer: out.text.split("\n") };
}

const text = (down: number, ...lines: string[]): string[] => lines.map((l, k) => words(72, down + 14 * k, l, "F 11"));

it("a word set aslant over each page is in none of its lines, and is named with its pages", async () => {
  const page = (line: string): string[] => [
    `0.8 g ${turned(170, 560, 45, "NOT YET", "B 90")} 0 g`,
    ...text(90, line),
    ...text(300, "The second part stands where the word crosses it, line", "after line, and is read as if nothing were there at all."),
  ];
  const m = await made([page("The first page says who may use the boat."), page("The next one says when.")]);
  expect(m.lines).toEqual([
    "The first page says who may use the boat.",
    "The second part stands where the word crosses it, line after line, and is read as if nothing were there at all.",
    "The next one says when.",
    "The second part stands where the word crosses it, line after line, and is read as if nothing were there at all.",
  ]);
  expect(m.answer.filter((l) => l.includes('"NOT YET" (pages 1 and 2)'))).toHaveLength(1);
}, MS);

it("lines drawn closer than their letters are high make a file, in a line spacing Word takes", async () => {
  const m = await made([[words(72, 100, "The boat is out", "F 24"), words(72, 109, "until four", "F 24"), words(72, 118, "on Sunday", "F 24")]]);
  expect(m.lines.join(" ")).toBe("The boat is out until four on Sunday");
}, MS);
