// ao new <file.docx> --from <file.pdf>: a margin is read from where the PDF's text shows it. Where every line of a page is
// short, or its longest are a table's, the right margin is as wide as the left; where lines wrap short of that, it is
// where they wrap. The bottom one is no wider than the top where the one page that ends has room left for what comes
// next, as before a heading kept with its text. The pages are drawn by hand on Letter paper, 612 pt by 792.
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, inAny, widthInAny, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterAll(removeCopies);
const MS = 120_000;

/** The margins, in points, of the file the pages drawn are made into. */
async function margins(pages: readonly (readonly string[])[]): Promise<{ right: number; bottom: number }> {
  const pdf = written("drawn.pdf", drawnPdf(pages));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  const mar = /<w:pgMar [^>]*>/u.exec(mainXml(docx))?.[0] ?? "";
  const side = (s: string): number => Number(new RegExp(`w:${s}="(\\d+)"`, "u").exec(mar)?.[1]) / 20;
  return { right: side("right"), bottom: side("bottom") };
}

const text = (down: number, ...lines: string[]): string[] => lines.map((l, k) => words(72, down + 14 * k, l, "F 11"));

it("on a page of short lines the right margin is the left one's, not what their longest leaves", async () => {
  const day = (k: number, a: string, b: string): string[] => [words(72, 140 + 16 * k, a), words(300, 140 + 16 * k, b)];
  const m = await margins([
    [
      ...text(80, "What the boats cost", "and who paid for it"),
      ...day(0, "Rope", "140.25"),
      ...day(1, "Paint", "218.40"),
      ...day(2, "Hinges", "306.75"),
      ...day(3, "Oars", "411.90"),
      ...text(230, "It is all paid."),
    ],
  ]);
  expect(m.right).toBeGreaterThanOrEqual(70);
  expect(m.right).toBeLessThanOrEqual(74);
}, MS);

it("where the lines wrap short of that, the right margin is where they wrap", async () => {
  const m = await margins([
    text(
      80,
      "The boat is washed on the slope before it is carried up,",
      "and turned over on the two beams that stand by the wall,",
      "so that nothing is left in it and the rain runs off it all",
      "through the winter. In spring it is turned back, and the",
      "seams are looked at one by one before it goes down.",
    ),
  ]);
  expect(m.right).toBeGreaterThanOrEqual(240);
}, MS);

it("a page that ended early, before a heading kept with its text, does not widen the bottom margin", async () => {
  const lines = Array.from({ length: 36 }, (_, k) => `Point ${k + 1}. The rope at this stage was changed and holds.`);
  const m = await margins([
    text(80, ...lines),
    [words(72, 84, "What the crew should do", "B 15"), ...text(110, "Check the rope each day.", "Count the oars twice.")],
  ]);
  // The first page's text starts 72 pt down and ends 218 pt over its foot.
  expect(m.bottom).toBeGreaterThanOrEqual(66);
  expect(m.bottom).toBeLessThanOrEqual(76);
}, MS);

it("a line that runs past the others, off the page's edge even, leaves the right margin where justified lines end", async () => {
  const line = "each of the seams is looked at one by one and then the boat goes down on a calm day again";
  const justified = Array.from({ length: 9 }, (_, k) => inAny(72, 80 + 14 * k, line, 10.75));
  const long = inAny(72, 230, "https://example.org/".concat("boats/and/oars/".repeat(7)), 10.75);
  const end = 72 + widthInAny(line, 10.75);
  const m = await margins([[...justified, long, ...text(260, "It is all paid.")]]);
  expect(Math.abs(m.right - (612 - end))).toBeLessThanOrEqual(2);
}, MS);
