// A printed note stays readable and whole. It is never set under 8 pt, even on a page an earlier ao printed smaller
// notes on: a note whose text has no room on its line at that size is refused, and the refusal offers the ways that
// keep its whole text before fewer words, those only where they keep every date, amount and name. A page's printed
// notes take its wider margin, below an earlier note there while they still start beside a line of their paragraph,
// and the other margin only where a note has no place in the wider one.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import {
  addNotes,
  firstBaseline,
  letterPage,
  printedNotes,
  stickyCount,
  type Printed,
} from "./testing/pdf-written.ts";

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

  it("is refused, never printed smaller, and the refusal offers it on screen with its whole text before fewer words", async () => {
    const { file, said } = await saved(letterPage(lines), [
      'printed on page 1 "Quillon": Wavewatch',
    ]);
    expect(printedNotes(file)).toEqual([]);
    expect(stickyCount(file)).toBe(0);
    expect(said).toMatch(/has no room level with what it marks for a printed note, even at 8 pt/u);
    expect(said).toMatch(
      /the note without printed, as an icon whose whole text opens on screen; .*only where fewer words keep every date, amount and name it gives/u,
    );
  });
});

describe("a printed note with no room beside its line, on a page with room lower down", () => {
  // Thirty lines run from edge to edge, and the page is empty under them.
  const lines = Array.from({ length: 30 }, (_, k) => text(20, 740 - 14 * k, k === 12 ? `Gudgeon${"W".repeat(53)}` : "W".repeat(57)));
  const words = "The 4 March list has 12 crews and no names: ask each for one by 9 April.";

  it("is offered its whole text printed there first, then on screen, then fewer words, and the first is taken as offered", async () => {
    const { file, said } = await saved(letterPage(lines), [`printed in green on page 1 "Gudgeon": ${words}`]);
    expect(printedNotes(file)).toEqual([]);
    const height =
      /write its whole text where the page has room, begun with what it is about, `(printed in green on page 1, \d+% down: )\.\.\.`; or, for a page read on screen, the note without printed, as an icon whose whole text opens on screen; or, only where fewer words keep every date, amount and name it gives, its text in those fewer words instead/u.exec(
        said,
      )?.[1];
    expect(height).toBeDefined();
    const notes = join(`${file}.ao`, "notes.md");
    writeFileSync(notes, readFileSync(notes, "utf8").replace('printed in green on page 1 "Gudgeon": ', height ?? ""));
    expect((await runAo(["save", file], {})).text).not.toMatch(/Not written/u);
    expect(printedNotes(file).map((n) => n.text)).toEqual([words]);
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
});

/**
 * Three paragraphs of lines 12 pt apart from x 100 to about 449, so the right margin is the wider: the first ends at y
 * 520 with a line that starts "Wren"; the second is four lines, from y 496, which starts "Rook", to y 460, the foot of
 * its last line about y 458.
 */
const PARAS = [
  ...Array.from({ length: 15 }, (_, k) => text(100, 700 - 12 * k, "W".repeat(37))),
  text(100, 520, `Wren${"W".repeat(33)}`),
  text(100, 496, `Rook${"W".repeat(34)}`),
  ...[484, 472, 460].map((y) => text(100, y, "W".repeat(37))),
  ...Array.from({ length: 29 }, (_, k) => text(100, 436 - 12 * k, "W".repeat(37))),
];
/** PARAS with the second paragraph two lines, the line at y 484 its last and short, ending about x 228. */
const SHORT_LAST = PARAS.filter((l) => !/ 4(72|60) Td /u.test(l)).map((l) =>
  l.includes(" 484 Td ") ? text(100, 484, "Wypg".repeat(5)) : l,
);
/** A page of `lines` with another author's printed note in the right margin, from y 508 down to `foot`. */
const remarked = (foot: number, lines: readonly string[] = PARAS): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream("", lines.join("\n")),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    `<< /Type /Annot /Subtype /FreeText /Rect [470 ${foot} 590 508] /Contents (An earlier remark) /DA (/Helv 9 Tf 0 g) >>`,
  ]);
const noted = (file: string, text: string): Printed => {
  const n = printedNotes(file).find((x) => x.text === text);
  if (n === undefined) throw new Error(`no printed note "${text}"`);
  return n;
};

describe("a printed note whose line an earlier note holds in the wider margin", () => {
  it("goes below that note in the same margin, still beside a line of its paragraph", async () => {
    const { file, said } = await saved(remarked(490), [
      'printed on page 1 "Rook": Held over three.',
    ]);
    expect(said).not.toMatch(/Not written/u);
    const n = noted(file, "Held over three.");
    expect(n.rect[0]).toBeGreaterThanOrEqual(449);
    expect(n.rect[3]).toBeLessThanOrEqual(490);
    expect(n.rect[3]).toBeGreaterThan(458);
  });

  it("goes into the margin beside its paragraph's short last line, though the earlier note reaches near its baseline", async () => {
    // The room the earlier note keeps ends half a point under the baseline of the line at y 484, above its descenders.
    const { file, said } = await saved(remarked(489.5, SHORT_LAST), [
      'printed on page 1 "Rook": Held over three.',
    ]);
    expect(said).not.toMatch(/Not written/u);
    const n = noted(file, "Held over three.");
    expect(n.rect[0]).toBeGreaterThanOrEqual(449);
    expect(n.rect[3]).toBeLessThanOrEqual(489.5);
    expect(n.rect[3]).toBeGreaterThan(481);
  });

  it("goes below a note the same save prints there, apart from it, in its column", async () => {
    // The first note's lines reach down beside the line that starts "Rook". Between two lines of one 9 pt note,
    // Helvetica leaves under 2 pt.
    const long =
      "Held over one: the fence, the water butt and both taps stay with the plot until March.";
    const { file, said } = await saved(letterPage(PARAS), [
      `printed on page 1 "Wren": ${long}`,
      'printed on page 1 "Rook": Held over three.',
    ]);
    expect(said).not.toMatch(/Not written/u);
    const [first, next] = [noted(file, long), noted(file, "Held over three.")];
    expect(first.rect[0]).toBeGreaterThanOrEqual(449);
    expect(next.rect[0]).toBeCloseTo(first.rect[0], 1);
    expect(first.rect[1] - next.rect[3]).toBeGreaterThanOrEqual(3);
    expect(next.rect[3]).toBeGreaterThan(458);
  });

  it("takes the other margin where that note holds the wider one beside every line of its paragraph", async () => {
    const { file } = await saved(remarked(450), ['printed on page 1 "Rook": Held over three.']);
    const n = noted(file, "Held over three.");
    expect(n.rect[2]).toBeLessThanOrEqual(100);
    expect(firstBaseline(n)).toBeCloseTo(496, 1);
  });
});
