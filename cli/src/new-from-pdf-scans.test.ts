// ao new <file.docx> --from <file.pdf>: a page that is a picture of a page has no words to give, whether one picture
// covers it, strips do, or it stands in white margins. The file holds the words of the other pages in their order and
// nothing made up; the receipt names each such page, the words it stood by, and what to do for its own. The pages are
// drawn by hand on Letter paper, 612 pt by 792.
import { afterAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, picture, words } from "./testing/drawn-pdf.ts";
import { bodyLines, removeCopies, written } from "./testing/files.ts";

afterAll(removeCopies);
const MS = 120_000;

const text = (down: number, ...lines: string[]): string[] => lines.map((l, k) => words(72, down + 30 * k, l, "F 11"));
const whole = picture(0, 0, 612, 792);

async function made(pages: readonly (readonly string[])[]): Promise<{ exit: number; said: string[]; lines: string[] }> {
  const pdf = written("drawn.pdf", drawnPdf(pages));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  const said = (out.text.split("\n\n")[0] ?? "").split("\n");
  if (out.exit !== 0) return { exit: out.exit, said, lines: [] };
  const lines = bodyLines(docx).map((l) => l.replace(/^\{\w+\} (?:\[[^\]]*\] )?/u, ""));
  return { exit: 0, said, lines: lines.filter((l) => l !== "" && !l.includes("⟦end of the document⟧")) };
}

const about = (said: readonly string[], page: RegExp): string => said.find((l) => page.test(l)) ?? "";

describe("pages that are pictures between pages of words", () => {
  it("are named with the words they stood by and what to do, and leave the words in their order", async () => {
    const m = await made([
      text(90, "The wall was mended in the spring of that year.", "It took four of them nine days."),
      [whole],
      [whole],
      text(90, "The gate was hung again when the wall was dry.", "Nobody has leaned on it since."),
      [whole],
    ]);
    expect(m.exit).toBe(0);
    expect(m.lines).toEqual([
      "The wall was mended in the spring of that year.",
      "It took four of them nine days.",
      "The gate was hung again when the wall was dry.",
      "Nobody has leaned on it since.",
    ]);
    const said = about(m.said, /^Pages 2, 3 and 5 are pictures of pages \(scans\): none of their words are in the Word file/u);
    expect(said).toContain('Pages 2 and 3 stood after "It took four of them nine days", page 5 stood after "Nobody has leaned on it since".');
    expect(said).toContain("To have their words, run a text recognition (OCR) tool over the PDF first, then ao new --from the PDF it gives, or type them in there.");
  }, MS);

  it("are known where strips make the picture, and where it stands in white margins", async () => {
    const strips = Array.from({ length: 6 }, (_, k) => picture(0, 132 * k, 612, 132 * (k + 1)));
    const m = await made([strips, [picture(60, 70, 552, 722)], text(90, "The wall was mended in the spring of that year.")]);
    expect(about(m.said, /^Pages 1 and 2 /u)).toMatch(/^Pages 1 and 2 are pictures of pages \(scans\).* stood before "The wall was mended in the spring"/u);
    expect(m.lines).toEqual(["The wall was mended in the spring of that year."]);
  }, MS);

  it("that carry a line set over the picture are said to give that line only", async () => {
    const m = await made([text(90, "The wall was mended in the spring of that year."), [whole, ...text(300, "Seen by the warden, 4 May")]]);
    expect(about(m.said, /^Page 2 /u)).toBe(
      "Page 2 is a picture with a few words set over it: the Word file has those words only, not the picture nor any words in it, which need OCR.",
    );
    expect(m.lines).toContain("Seen by the warden, 4 May");
  }, MS);
});

it("a PDF of scans alone makes no file and says what to do first", async () => {
  const m = await made([[whole], [whole]]);
  expect(m.exit).toBe(2);
  expect(m.said.join("\n")).toContain("Nothing was made. To have its words, run a text recognition (OCR) tool over the PDF first, then ao new --from the PDF it gives.");
}, MS);

it("pages that hold no more than the same two lines each keep them, where the file was refused as one with no words", async () => {
  const m = await made([1, 2, 3].map((n) => [...text(60, `Of the wall, page ${n} of 3`), ...text(84, "To be written when it is dry.")]));
  expect(m.exit).toBe(0);
  expect(m.lines.filter((l) => l === "To be written when it is dry.")).toHaveLength(3);
}, MS);
