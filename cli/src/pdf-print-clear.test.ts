// A printed note keeps clear of what the page prints: an answer ao wrote into it, in this save or an earlier one, as
// of the page's own text. A black box holds one label; another goes beside it and the receipt says why. A note goes
// to the nearest room on its line, never past a free gap to the far margin. A page keeps one size of printed note
// across saves, a smaller one only where a note does not fit at it, and a note an earlier ao printed in a border
// loses it when its text changes. On a turned page a note's drawing turns with it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import {
  addNotes,
  boxAnchors,
  letterPage,
  pageAnswers,
  printedNotes,
  type Box,
  type Printed,
} from "./testing/pdf-written.ts";

afterEach(removeCopies);

const CLEAR = 6;
const text = (x: number, y: number, s: string): string =>
  `0 g BT /F1 10 Tf ${x} ${y} Td (${s}) Tj ET`;
const rules = (ls: readonly (readonly [number, number, number, number])[]): string =>
  `0 0 0 RG 0.75 w ${ls.map(([a, b, c, d]) => `${a} ${b} m ${c} ${d} l S`).join(" ")}`;
const overlap = (a: Box, b: Box): boolean =>
  a[0] < b[2] && b[0] < a[2] && a[1] < b[3] && b[1] < a[3];
const grown = (r: Box, by: number): Box => [r[0] - by, r[1] - by, r[2] + by, r[3] + by];
const noted = (file: string, words: string): Printed => {
  const n = printedNotes(file).find((x) => x.text === words);
  if (n === undefined) throw new Error(`no printed note "${words}"`);
  return n;
};

/** Helvetica's advance widths, per mille of the size, for the answers these tests write. */
const WIDTH: Readonly<Record<string, number>> = {
  V: 667,
  a: 556,
  s: 500,
  t: 278,
  e: 556,
  r: 333,
  b: 556,
  y: 500,
};
/** An answer's glyphs in the page's space, from its first run: its advance, Helvetica's ascent and descent. */
function answerInk(file: string, words: string): Box {
  const a = pageAnswers(file).find((x) => x.text === words);
  const run = a?.runs[0];
  if (a === undefined || run === undefined) throw new Error(`no answer "${words}"`);
  const w = [...words].reduce((n, c) => n + (WIDTH[c] ?? 1000), 0) * (a.size / 1000);
  return [run.x, run.y - 0.207 * a.size, run.x + w, run.y + 0.718 * a.size];
}

/** A register whose answer boxes run from their labels to the right edge of its text: a label's line is full but for its box. */
const WIDE = letterPage([
  ...["Family name", "Town", "Occupation"].flatMap((label, k) => {
    const [top, bottom] = [724 - 30 * k, 700 - 30 * k];
    return [
      rules([
        [16, top, 590, top],
        [16, bottom, 590, bottom],
        [16, bottom, 16, top],
        [96, bottom, 96, top],
        [590, bottom, 590, top],
      ]),
      text(18, bottom + 8, label),
    ];
  }),
  text(18, 560, "Return this form to the office by the end of the month, please."),
]);
const fieldsPath = (file: string): string => join(`${file}.ao`, "fields.md");
function setValues(file: string, values: Readonly<Record<string, string>>): void {
  const out = readFileSync(fieldsPath(file), "utf8")
    .split("\n")
    .map((l) => {
      const key = Object.keys(values).find((w) => l.startsWith("{") && l.includes(w));
      return key === undefined ? l : `${l.slice(0, l.lastIndexOf(":") + 1)} ${values[key] ?? ""}`;
    });
  writeFileSync(fieldsPath(file), out.join("\n"));
}
const SEEN = "Spelling checked with the member";

describe("a printed note beside an answer written into the page", () => {
  it("keeps clear of an answer an earlier save wrote, as of the page's own text", async () => {
    const file = written("Wide.pdf", WIDE);
    await runAo(["open", file], {});
    setValues(file, { "Family name": "Vasterby" });
    expect((await runAo(["save", file], {})).exit).toBe(0);
    await runAo(["open", file], {});
    addNotes(file, [`printed on page 1 "Family name": ${SEEN}`]);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(overlap(noted(file, SEEN).rect, grown(answerInk(file, "Vasterby"), CLEAR - 0.01))).toBe(
      false,
    );
  });

  it("keeps clear of an answer the same save writes", async () => {
    const file = written("Wide.pdf", WIDE);
    await runAo(["open", file], {});
    setValues(file, { "Family name": "Vasterby" });
    addNotes(file, [`printed on page 1 "Family name": ${SEEN}`]);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(overlap(noted(file, SEEN).rect, grown(answerInk(file, "Vasterby"), CLEAR - 0.01))).toBe(
      false,
    );
  });
});

const BOX: Box = [200, 400, 360, 440];
describe("a black box holds one label", () => {
  it("so a second label in the same save goes beside it, and the receipt says why", async () => {
    const file = written("Boxes.pdf", letterPage(["0 g 200 400 160 40 re f"]));
    await runAo(["open", file], {});
    const b = boxAnchors(file, 1)[0] ?? "";
    addNotes(file, [
      `printed on {${b}}: Kept back under rule nine.`,
      `printed on {${b}}: Also rule ten.`,
    ]);
    const said = (await runAo(["save", file], {})).text;
    const [first, second] = [
      noted(file, "Kept back under rule nine."),
      noted(file, "Also rule ten."),
    ];
    expect(first.colour).toBe("1 g");
    expect(overlap(second.rect, BOX)).toBe(false);
    expect(said).toMatch(/the black box holds another note, so its text is printed/u);
  });

  it("so a label a later save adds goes beside the box an earlier save labelled", async () => {
    const file = written("Boxes.pdf", letterPage(["0 g 200 400 160 40 re f"]));
    await runAo(["open", file], {});
    const b = boxAnchors(file, 1)[0] ?? "";
    addNotes(file, [`printed on {${b}}: Kept back under rule nine.`]);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    await runAo(["open", file], {});
    addNotes(file, [`printed on {${boxAnchors(file, 1)[0] ?? ""}}: Also rule ten.`]);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(overlap(noted(file, "Also rule ten.").rect, BOX)).toBe(false);
    expect(noted(file, "Kept back under rule nine.").colour).toBe("1 g");
  });
});

describe("a printed note's room on its line", () => {
  it("is the nearest that holds it: a free cell of its row before the far margin", async () => {
    // A row from 20 to 492 pt: its first cell full to its rule, its middle cell empty, its last cell full. The left
    // margin holds no word; the right margin holds the note on two lines, the middle cell on one, 300 pt nearer.
    const bytes = letterPage([
      rules([
        [20, 620, 492, 620],
        [20, 600, 492, 600],
        ...[20, 198, 348, 492].map((x) => [x, 600, x, 620] as const),
      ]),
      text(24, 606, "Clause alpha with words to the rule"),
      text(352, 606, "Clause gamma runs to the rule"),
    ]);
    const file = written("Row.pdf", bytes);
    await runAo(["open", file], {});
    addNotes(file, ['printed on page 1 "Clause alpha": First note for the empty cell']);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const n = noted(file, "First note for the empty cell");
    expect(n.rect[0]).toBeGreaterThanOrEqual(198);
    expect(n.rect[2]).toBeLessThanOrEqual(348);
    expect(n.rect[1] < 620 && n.rect[3] > 600).toBe(true);
  });
});

describe("the printed notes of a page across saves", () => {
  // The first line's nearest room, left of it, holds a long note only small; the room right of it holds it at 9 pt.
  const PAGE = letterPage([
    text(72, 700, "First line of the page with some words"),
    text(
      70,
      650,
      "Second line of the page with other words that run on and on toward the right side of the body column here and there",
    ),
    text(72, 600, "Third line of the page"),
  ]);
  const LONG = "A longer note now written with more words that need room";

  it("take the size the page's notes have where they fit at it", async () => {
    const file = written("Saves.pdf", PAGE);
    await runAo(["open", file], {});
    addNotes(file, ['printed on page 1 "Third line": Seen.']);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    await runAo(["open", file], {});
    addNotes(file, [`printed on page 1 "First line": ${LONG}`]);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(noted(file, LONG).size).toBe(noted(file, "Seen.").size);
  });

  it("and a smaller size only where a note does not fit at it", async () => {
    // The second line's margins are 45 and 4 pt wide: "Agreement" takes 48 pt at 9 pt, 43 at 8 pt, with its box's 2 pt.
    const file = written("Saves.pdf", PAGE);
    await runAo(["open", file], {});
    addNotes(file, ['printed on page 1 "Third line": Seen.']);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    await runAo(["open", file], {});
    addNotes(file, ['printed on page 1 "Second line": Agreement']);
    expect((await runAo(["save", file], {})).text).not.toMatch(/Not written/u);
    expect(noted(file, "Agreement").size).toBeLessThan(noted(file, "Seen.").size);
  });

  it("a note an earlier ao printed in a border is drawn again, with none, when its text changes", async () => {
    const bytes = pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
      stream("", text(72, 700, "First line of the page")),
      "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      "<< /Type /Annot /Subtype /FreeText /Rect [200 694 244 707] /Contents (Short note) /NM (ao-2026-12-01T00:00:00.000Z-op1) /F 4 /DA (/Helv 9 Tf 0 g) /BS << /W 0.75 >> /P 3 0 R /AP << /N 7 0 R >> >>",
      stream(
        "/Type /XObject /Subtype /Form /BBox [0 0 44 13]",
        "0 G 0.75 w 0.4 0.4 43.2 12.2 re S",
      ),
    ]);
    const file = written("Bordered.pdf", bytes);
    await runAo(["open", file], {});
    const notes = join(`${file}.ao`, "notes.md");
    writeFileSync(
      notes,
      readFileSync(notes, "utf8").replace(/: Short note$/mu, ": Short note, now longer"),
    );
    expect((await runAo(["save", file], {})).text).not.toMatch(/Not written/u);
    expect(noted(file, "Short note, now longer").border).toBe(0);
  });
});

/** A page shown turned a quarter, its lines drawn upright as shown. */
const TURNED = pdfBytes([
  "<< /Type /Catalog /Pages 2 0 R >>",
  "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
  "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Rotate 90 /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
  stream(
    "",
    [
      "q 0 1 -1 0 612 0 cm",
      text(72, 500, "A line of the body that ends well short of the edge"),
      "Q",
    ].join("\n"),
  ),
  "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
]);

describe("a printed note on a turned page", () => {
  it("has a drawing that turns with the page onto its box, so no viewer squashes it to fit", async () => {
    const file = written("Turned.pdf", TURNED);
    await runAo(["open", file], {});
    addNotes(file, ['printed on page 1 "A line of the body": Checked against the ledger.']);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const n = noted(file, "Checked against the ledger.");
    // The drawing's box as its /Matrix sets it, against the /Rect it is mapped onto (PDF 32000-1, 12.5.5).
    const [a = 0, b = 0, c = 0, d = 0] = n.matrix ?? [1, 0, 0, 1];
    const [w, h] = [n.bbox[2] - n.bbox[0], n.bbox[3] - n.bbox[1]];
    const across = Math.abs(a * w) + Math.abs(c * h);
    const up = Math.abs(b * w) + Math.abs(d * h);
    expect(Math.abs(across - (n.rect[2] - n.rect[0]))).toBeLessThan(0.5);
    expect(Math.abs(up - (n.rect[3] - n.rect[1]))).toBeLessThan(0.5);
  });
});
