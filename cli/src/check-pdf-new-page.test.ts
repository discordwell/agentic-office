// A page put into a finished PDF with measures of its own: ao check names it once, with what is off and the measures of
// the pages beside it. A page set as they are, or one of another document put in behind them, is not named.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { appended } from "./testing/pdf-bytes.ts";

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
    '- page 6: this new page is not set like the pages beside it: its text starts at 97 pt, theirs 72 pt from the left edge; its heading stands 80 pt, theirs 60 pt from the top; its footer stands 44 pt, theirs 32 pt from the foot; the contents on page 1 do not list "Fire". Unless another look was asked for, set it with their measures, and write its line in the contents, with page 6.',
  ]);
});

it("says nothing of an old page that has more on it now", async () => {
  const last = (...more: readonly string[]): string[] => [words(97, 60, "- Whoever takes the hoist signs."), ...more.map((l, k) => words(97, 90 + 14 * k, l)), words(72, 760, "Yard guide"), words(500, 760, "Page 6")];
  const of = (page6: string[]): string => written("Yard guide.pdf", drawnPdf([contents(HEADS), ...HEADS.map((h, k) => page(h, k + 2, USUAL)), page6]));
  const more = ["- Two people stand by, one at the rope and one at the brake of the winch.", "- Loads over half a ton wait for the warden.", "- After dark the lamp on the arm is lit.", "- The chain is oiled when the clocks change.", "- Children stay behind the white line.", "- Wet slings hang in the shed until they are dry.", "- A torn strap goes to the store for a new one.", "- Nothing is left in the air over lunch."];
  const { text } = await runAo(["check", of(last(...more)), "--against", of(last())], {});
  expect(text).not.toContain("this new page is not set like");
});

it("says nothing of a page set as those beside it, nor of one of another document", async () => {
  expect(await said([...HEADS, "Fire"], page("Fire", 6, USUAL))).toEqual([]);
  expect(await said(HEADS, [words(110, 100, "To the members of the club", "B 20"), ...LINES.map((l, k) => words(110, 140 + 18 * k, l, "F 9"))])).toEqual([]);
});

it("says nothing of a document put in whole whose own numbers start anew, and names new pages that count on", async () => {
  const old = ["1. Gate", "2. Store", "3. Hoist", "4. Keys"].map((h, k) => page(h, k + 1, USUAL));
  const lines = async (...heads: readonly string[]): Promise<string[]> => {
    const now = drawnPdf([...old, ...heads.map((h, k) => page(h, k + 5, { x: 97, down: 80, foot: 748 }))]);
    const { text } = await runAo(["check", written("Yard guide.pdf", now), "--against", written("Yard guide, as it was.pdf", drawnPdf(old))], {});
    return text.split("\n").filter((l) => l.startsWith("- "));
  };
  expect(await lines("1. Lamps", "2. Ropes", "3. Boats")).toEqual([]);
  expect(await lines("5. Lamps", "6. Ropes", "7. Boats")).toEqual([expect.stringMatching(/^- page 5: this new page is not set like the pages beside it: .* 2 more like it: page 6, page 7\.$/u)]);
});

it("says nothing of a page that only bookmarks list, as a document put in whole brings its own", async () => {
  const titles = ["Letter to the members", "What we ask", "What we give"];
  const letter = titles.flatMap((t, k) => [words(97, 90 + 150 * k, t, "B 20"), ...LINES.map((l, n) => words(97, 120 + 150 * k + 18 * n, l, "F 12"))]);
  const now = appended(drawnPdf([contents(HEADS), ...HEADS.map((h, k) => page(h, k + 2, USUAL)), letter]), [
    [1, "<< /Type /Catalog /Pages 2 0 R /Outlines 90 0 R >>"],
    [90, "<< /Type /Outlines /First 91 0 R /Last 93 0 R /Count 3 >>"],
    ...titles.map((t, k): [number, string] => [91 + k, `<< /Title (${t}) /Parent 90 0 R /D#65st [8 0 R /Fit] ${k === 2 ? "" : `/Next ${92 + k} 0 R`} >>`]),
  ]);
  const { text } = await runAo(["check", written("Yard guide.pdf", now), "--against", written("Yard guide, as it was.pdf", OLD)], {});
  expect(text.split("\n").filter((l) => l.startsWith("- "))).toEqual([]);
});

it("says nothing of the pages of a file that its own program set anew under a longer text", async () => {
  const more = HEADS.map((h, k) => page(h, k + 2, USUAL).map((w, i) => (k === 3 && i > 0 && i < 5 ? words(72, 98 + 14 * i, `${LINES[i - 1]} ${h}`) : w)));
  const now = drawnPdf([contents(HEADS), ...more, page("Fire", 6, { x: 97, down: 80, foot: 748 })]);
  const { text } = await runAo(["check", written("Yard guide.pdf", now), "--against", written("Yard guide, as it was.pdf", OLD)], {});
  expect(text).not.toContain("not set like the pages beside it");
});
