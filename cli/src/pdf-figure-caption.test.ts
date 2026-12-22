// A large figure with a small caption on the line under it, as a report's summary cards set them, reads as two lines,
// each whole: the caption's letters are not taken into the figure's line. A subscript and a superscript, set much
// smaller within a line, stay in it.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const page = (ops: readonly string[]): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
    stream("", ops.join("\n")),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);

/** The first page's text lines as ao lays them out, without the page's head line. */
async function lines(name: string, bytes: Uint8Array): Promise<string[]> {
  const file = written(name, bytes);
  const open = await runAo(["open", file], NO_RENDERER);
  if (open.exit !== 0) throw new Error(open.text);
  return readFileSync(join(`${file}.ao`, "pages", "01.md"), "utf8")
    .split("\n")
    .slice(1)
    .filter((l) => l.trim() !== "");
}

/** A card at x: a 32 pt figure, and a 14 pt caption 17 pt under it. */
const card = (x: number, figure: string, caption: string): string[] => [
  `BT /F1 32 Tf ${x} 700 Td (${figure}) Tj ET`,
  `BT /F1 14 Tf ${x} 683 Td (${caption}) Tj ET`,
];

it("reads a large figure and the small caption under it as two whole lines", async () => {
  const text = (
    await lines(
      "Depot.pdf",
      page([
        "BT /F1 12 Tf 72 740 Td (The week at the depot) Tj ET",
        ...card(72, "48,200", "parcels sorted"),
        ...card(330, "9", "vans on the road"),
      ]),
    )
  ).join("\n");
  expect({
    figures: ["48,200", "9"].filter((w) => new RegExp(`(^|[ #|])${w}($|[ |])`, "mu").test(text)),
    captions: ["parcels sorted", "vans on the road"].filter((w) => text.includes(w)),
  }).toEqual({ figures: ["48,200", "9"], captions: ["parcels sorted", "vans on the road"] });
});

it("reads each card's lines whole where one card's figure sits higher than its neighbours'", async () => {
  // Set as a drawn deck sets cards whose words are centred: 20.4 pt from figure to caption, and the card whose
  // caption takes two lines 8.5 pt higher.
  const text = (
    await lines(
      "Rounds.pdf",
      page([
        "BT /F1 32 Tf 72 700 Td (48,200) Tj ET",
        "BT /F1 14 Tf 72 679.6 Td (parcels sorted) Tj ET",
        "BT /F1 32 Tf 250 708.5 Td (9) Tj ET",
        "BT /F1 14 Tf 250 688.1 Td (vans and electric bikes) Tj ET",
        "BT /F1 14 Tf 250 671 Td (out on the road) Tj ET",
        "BT /F1 32 Tf 430 700 Td (71,400) Tj ET",
        "BT /F1 14 Tf 430 679.6 Td (letters carried) Tj ET",
      ]),
    )
  ).join("\n");
  const whole = ["48,200", "parcels sorted", "vans and electric bikes", "71,400", "letters carried"];
  expect(whole.filter((w) => text.includes(w))).toEqual(whole);
});

it("keeps a subscript and a superscript in their line", async () => {
  const got = await lines(
    "Notes.pdf",
    page([
      "BT /F1 12 Tf 72 700 Td (Water is H) Tj /F1 7 Tf -2 Ts (2) Tj /F1 12 Tf 0 Ts (O and energy is mc) Tj /F1 7 Tf 5 Ts (2) Tj ET",
    ]),
  );
  expect(got).toEqual(["Water is H2O and energy is mc2"]);
});

it("keeps subscripts set deep under their line, each in its own line, where the next line has one too", async () => {
  // 5 pt letters 4 pt under words of 12 and of 10 pt: eight tenths of their own size.
  const got = await lines(
    "Sums.pdf",
    page([
      "BT /F1 12 Tf 72 700 Td (Water is H) Tj /F1 5 Tf -4 Ts (2) Tj /F1 12 Tf 0 Ts (O and x) Tj /F1 5 Tf -4 Ts (ij) Tj /F1 12 Tf 0 Ts ( is the sum) Tj ET",
      "BT /F1 12 Tf 72 640 Td (Salt is a) Tj /F1 5 Tf -4 Ts (3) Tj /F1 12 Tf 0 Ts ( by weight) Tj ET",
      "BT /F1 12 Tf 72 625 Td (Lime is a) Tj /F1 5 Tf -4 Ts (5) Tj /F1 12 Tf 0 Ts ( by weight) Tj ET",
      "BT /F1 10 Tf 72 560 Td (Ash is b) Tj /F1 5 Tf -4 Ts (n) Tj ET",
    ]),
  );
  expect(got).toEqual([
    "Water is H2O and xij is the sum",
    // Two lines 15 pt apart are a paragraph of two lines.
    "Salt is a3 by weight Lime is a5 by weight",
    "Ash is bn",
  ]);
});

it("keeps a long subscript within seven tenths of its size of the baseline in its line where the file draws it last", async () => {
  // At 12 pt "The share is s" is 75.4 pt wide in Helvetica, and the 7 pt subscript 51.8, set 4.2 pt under the line.
  const got = await lines(
    "Last.pdf",
    page([
      "BT /F1 12 Tf 72 700 Td (The share is s) Tj ET",
      "BT /F1 12 Tf 202.5 700 Td (of the whole) Tj ET",
      "BT /F1 12 Tf 72 660 Td (Rain is water) Tj ET",
      "BT /F1 7 Tf 147.4 695.8 Td (paid each month) Tj ET",
    ]),
  );
  expect(got).toEqual(["The share is spaid each month of the whole", "Rain is water"]);
});

it("keeps short scripts set deep or high in their line where the file draws them after the rest of the page", async () => {
  // The scripts of 6 pt stand 5 pt under and over words of 12 pt, which are 56.0 and 42.7 pt wide before them.
  const got = await lines(
    "Apart.pdf",
    page([
      "BT /F1 12 Tf 72 700 Td (Water is H) Tj ET",
      "BT /F1 12 Tf 131.4 700 Td (O and the yard is wet) Tj ET",
      "BT /F1 12 Tf 72 640 Td (Salt is a) Tj ET",
      "BT /F1 12 Tf 121.6 640 Td (by weight) Tj ET",
      "BT /F1 12 Tf 72 560 Td (Rain is water) Tj ET",
      "BT /F1 6 Tf 128 695 Td (2) Tj ET",
      "BT /F1 6 Tf 114.9 645 Td (3) Tj ET",
    ]),
  );
  expect(got).toEqual(["Water is H2O and the yard is wet", "Salt is a3 by weight", "Rain is water"]);
});

it("leaves a line whole beside a small figure drawn apart that stands clear of the letter before it", async () => {
  // The 5 pt figure starts 3.5 pt after the H, which ends at 146, and ends just before the O.
  const got = await lines(
    "Clear.pdf",
    page([
      "BT /F1 12 Tf 72 500 Td (Last drawn: H) Tj ET",
      "BT /F1 12 Tf 153 500 Td (O is wet) Tj ET",
      "BT /F1 5 Tf 149.5 496 Td (2) Tj ET",
    ]),
  );
  expect(got[0]).toBe("Last drawn: H O is wet");
});
