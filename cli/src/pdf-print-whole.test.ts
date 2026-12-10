// A printed note stays readable and whole. It is never set under 8 pt, even on a page an earlier ao printed smaller
// notes on: a note whose text has no room on its line at that size is refused, and the refusal offers the note on
// screen with its whole text first, and fewer words only where they keep every date, amount and name. A page's printed
// notes take its wider margin, and the other only where a note has no place in the wider one.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { addNotes, letterPage, printedNotes, stickyCount } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** The page's own text, Helvetica 10 pt at a baseline. */
const text = (x: number, y: number, s: string): string =>
  `0 g BT /F1 10 Tf ${x} ${y} Td (${s}) Tj ET`;
/** Lines 12 pt apart from y 100 to 700, each `fill` from `x`, but `own` at their baselines. */
const page = (x: number, fill: string, own: ReadonlyMap<number, string>): string[] =>
  Array.from({ length: 51 }, (_, k) => 100 + 12 * k).map((y) => text(x, y, own.get(y) ?? fill));

async function saved(
  bytes: Uint8Array,
  lines: readonly string[],
): Promise<{ file: string; said: string }> {
  const file = written("Roster.pdf", bytes);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, lines);
  return { file, said: (await runAo(["save", file], {})).text };
}

describe("a printed note that has room on its line only under 8 pt", () => {
  // Every line runs from x 20 to about 558, so the right margin, 12 pt short of the edge and 6 pt clear of the text,
  // is about 35 pt across: "Wavewatch" fits it at 6.5 pt (33.6 pt wide) and not at 8 pt (41.3 pt).
  const lines = page(20, "W".repeat(57), new Map([[400, `Quillon${"W".repeat(53)}`]]));

  it("is refused, never printed smaller, and the refusal offers it on screen with its whole text first", async () => {
    const { file, said } = await saved(letterPage(lines), [
      'printed on page 1 "Quillon": Wavewatch',
    ]);
    expect(printedNotes(file)).toEqual([]);
    expect(stickyCount(file)).toBe(0);
    expect(said).toMatch(/has no room level with what it marks for a printed note, even at 8 pt/u);
    expect(said).toMatch(
      /write the note without printed, as an icon whose whole text opens on screen; or, only where fewer words keep every date, amount and name it gives/u,
    );
  });
});

describe("a page that holds notes an earlier ao printed under 8 pt", () => {
  it("takes a new printed note at 8 pt or more, not at their size", async () => {
    const bytes = pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
      stream(
        "",
        [text(72, 700, "First line of the page"), text(72, 600, "Quillon terms")].join("\n"),
      ),
      "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      "<< /Type /Annot /Subtype /FreeText /Rect [200 697 236 704] /Contents (Small note) /NM (ao-2026-12-01T00:00:00.000Z-op1) /F 4 /DA (/Helv 6 Tf 0.8 0 0 rg) /BS << /W 0 >> /P 3 0 R /AP << /N 7 0 R >> >>",
      stream(
        "/Type /XObject /Subtype /Form /BBox [0 0 36 7] /Resources << /Font << /Helv 5 0 R >> >>",
        "BT /Helv 6 Tf 0.8 0 0 rg 0 1.3 Td (Small note) Tj ET",
      ),
    ]);
    const { file, said } = await saved(bytes, [
      'printed on page 1 "Quillon terms": Held over four.',
    ]);
    expect(said).not.toMatch(/Not written/u);
    const n = printedNotes(file).find((x) => x.text === "Held over four.");
    expect(n?.size).toBeGreaterThanOrEqual(8);
  });
});

/** Lines from x 100 to about 449 on a Letter page: the left margin is 100 pt across, the right one about 163. */
const NARROW = page(
  100,
  "W".repeat(37),
  new Map([
    [604, `Plover${"W".repeat(34)}`],
    [508, `Wattle${"W".repeat(34)}`],
    [400, `Rook${"W".repeat(34)}`],
  ]),
);
/** The page with another author's printed note in the right margin level with the line at 400. */
const WITH_NOTE = pdfBytes([
  "<< /Type /Catalog /Pages 2 0 R >>",
  "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
  "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
  stream("", NARROW.join("\n")),
  "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  "<< /Type /Annot /Subtype /FreeText /Rect [470 394 590 412] /Contents (An earlier remark) /DA (/Helv 9 Tf 0 g) >>",
]);

describe("the printed notes of a page", () => {
  it("take the page's wider margin, though another margin is nearer what they mark", async () => {
    const { file, said } = await saved(WITH_NOTE, [
      'printed on page 1 "Plover": Held over one.',
      'printed on page 1 "Wattle": Held over two.',
    ]);
    expect(said).not.toMatch(/Not written/u);
    const ours = printedNotes(file).filter((n) => n.text.startsWith("Held over"));
    expect(ours.map((n) => n.text).sort()).toEqual(["Held over one.", "Held over two."]);
    for (const n of ours) expect(n.rect[0], n.text).toBeGreaterThanOrEqual(449);
  });

  it("take the other margin where the wider one has no room level with what a note marks", async () => {
    const { file } = await saved(WITH_NOTE, ['printed on page 1 "Rook": Held over three.']);
    const n = printedNotes(file).find((x) => x.text === "Held over three.");
    if (n === undefined) throw new Error("no printed note");
    expect(n.rect[2]).toBeLessThanOrEqual(100);
    expect(n.rect[1] < 410 && n.rect[3] > 398).toBe(true);
  });
});
