// A page put into a finished PDF with measures of its own: ao check names it once, with what is off and the measures of
// the pages beside it. A page set as they are, or one of another document put in behind them, is not named.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const LINES = ["The gate is shut at dusk, and the last one out hangs the key on its hook.", "Whoever finds it open tells the office the same day.", "Nobody goes on the quay alone after dark.", "The lamp by the door stays lit."];
interface Set {
  readonly x: number;
  readonly down: number;
  readonly foot: number;
}
const page = (head: string, n: number, { x, down, foot }: Set, lines = LINES): string[] => [
  words(x, down, head, "B 14"),
  ...lines.map((l, k) => words(x, down + 24 + 14 * k, `${l} ${head}`)),
  words(72, foot, "Yard guide"),
  words(500, foot, `Page ${n}`),
];
const USUAL = { x: 72, down: 60, foot: 760 };
const contents = (heads: readonly string[]): string[] => [words(72, 60, "Contents", "B 14"), ...heads.map((h, k) => words(72, 100 + 20 * k, `${h} ${".".repeat(60)} ${k + 2}`)), words(72, 760, "Yard guide"), words(500, 760, "Page 1")];
const HEADS = ["Gate", "Store", "Hoist", "Keys"];
const OLD = drawnPdf([contents(HEADS), ...HEADS.map((h, k) => page(h, k + 2, USUAL))]);

async function said(listed: readonly string[], put: readonly string[]): Promise<string[]> {
  const now = drawnPdf([contents(listed), ...HEADS.map((h, k) => page(h, k + 2, USUAL)), put]);
  const { text } = await runAo(["check", written("Yard guide.pdf", now), "--against", written("Yard guide, as it was.pdf", OLD)], {});
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a new page set with measures of its own that the contents do not list", async () => {
  expect(await said(HEADS, page("Fire", 6, { x: 97, down: 80, foot: 748 }))).toEqual([
    '- page 6: this new page is not set like the pages beside it: its text starts at 97 pt, theirs 72 pt from the left edge; its heading stands 80 pt, theirs 60 pt from the top; its footer stands 44 pt, theirs 32 pt from the foot; the contents on page 1 do not list "Fire". Set it with their measures, and write its line in the contents, with page 6.',
  ]);
});

it("says nothing of a page set as those beside it, nor of one of another document", async () => {
  expect(await said([...HEADS, "Fire"], page("Fire", 6, USUAL))).toEqual([]);
  expect(await said(HEADS, [words(110, 100, "To the members of the club", "B 20"), ...LINES.map((l, k) => words(110, 140 + 18 * k, l, "F 9"))])).toEqual([]);
});
