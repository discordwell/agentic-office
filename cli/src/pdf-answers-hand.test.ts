// An answer written into a form with no fields looks like the form's own hand: at the size of the words that ask for
// it, or of the page's text where those are set smaller; its first line on their baseline where they share its row,
// else at the top of its box; starting where the other answers of its column start, whatever the box's height; and an
// address that fits one line of its box on that line, though the box is tall enough for a part a line.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { pageAnswers, type Answered } from "./testing/pdf-written.ts";

afterEach(removeCopies);

/** Helvetica's cap height and descender, in thousandths of its size (its AFM). */
const CAP = 718;
const DESCENT = 207;

const text = (x: number, y: number, s: string): string =>
  `0 g BT /F1 10 Tf ${x} ${y} Td (${s}) Tj ET`;
const label = (x: number, y: number, s: string): string =>
  `0 g BT /F2 9 Tf ${x} ${y} Td (${s}) Tj ET`;
const rule = ([a, b, c, d]: readonly [number, number, number, number]): string =>
  `${a} ${b} m ${c} ${d} l S`;

/** Each label of the table, at 9 pt bold on the first line of its cell, and its row's top and foot. */
const ROWS: readonly (readonly [string, number, number])[] = [
  ["Full name", 724, 700],
  ["Address", 700, 664],
  ["Postcode", 664, 640],
];
/** The box asked for by the line printed above it. */
const BELOW = { x0: 72, y0: 560, x1: 432, y1: 600 } as const;

function form(): Uint8Array {
  const drawn = [
    "0 0 0 RG 0.75 w",
    ...[724, 700, 664, 640].map((y) => rule([72, y, 432, y])),
    ...[72, 172, 432].map((x) => rule([x, 640, x, 724])),
    `${BELOW.x0} ${BELOW.y0} ${BELOW.x1 - BELOW.x0} ${BELOW.y1 - BELOW.y0} re S`,
  ];
  const words = [
    text(72, 760, "Write clearly and give this sheet to the club secretary at any session."),
    text(72, 746, "We answer within ten working days, and a club card follows by post."),
    ...ROWS.map(([s, top]) => label(77, top - 10, s)),
    text(72, 612, "Other notes for the club?"),
  ];
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R /F2 6 0 R >> >> >>",
    stream("", [...drawn, ...words].join("\n")),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>",
  ]);
}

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

async function filled(): Promise<ReadonlyMap<string, Answered>> {
  const file = written("Signup.pdf", form());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  setValues(file, {
    "Full name": "Ivo Brevick",
    Address: "14 Mill Row, Thornbury",
    Postcode: "TB2 9QX",
    "Other notes": "Mornings only.",
  });
  const said = await runAo(["save", file], {});
  expect(said.text).not.toMatch(/not written/iu);
  expect(said.exit).toBe(0);
  return new Map(pageAnswers(file).map((a) => [a.text, a]));
}

const runsOf = (a: ReadonlyMap<string, Answered>, value: string): Answered["runs"] =>
  a.get(value)?.runs ?? [];

it("writes each answer at the page's text size where the words that ask for it are smaller", async () => {
  const a = await filled();
  const sizes = ["Ivo Brevick", "14 Mill Row, Thornbury", "TB2 9QX", "Mornings only."].map(
    (v) => a.get(v)?.size,
  );
  expect(sizes).toEqual([10, 10, 10, 10]);
});

it("sets an answer's first line on the baseline of the words that ask for it, in its row", async () => {
  const a = await filled();
  for (const [value, top] of [
    ["Ivo Brevick", 724],
    ["14 Mill Row, Thornbury", 700],
    ["TB2 9QX", 664],
  ] as const) {
    const first = runsOf(a, value)[0];
    expect(first?.y, value).toBeCloseTo(top - 10, 1);
  }
});

it("starts the answers of one column at one x, in a tall box as in a short one", async () => {
  const a = await filled();
  const starts = ["Ivo Brevick", "14 Mill Row, Thornbury", "TB2 9QX"].map(
    (v) => runsOf(a, v)[0]?.x ?? Number.NaN,
  );
  expect(Math.max(...starts) - Math.min(...starts)).toBeLessThan(0.05);
});

it("keeps an address on one line where it fits its box, though the box holds two", async () => {
  const a = await filled();
  expect(runsOf(a, "14 Mill Row, Thornbury").map((r) => r.s)).toEqual(["14 Mill Row, Thornbury"]);
  expect(runsOf(a, "Ivo Brevick").map((r) => r.s)).toEqual(["Ivo Brevick"]);
});

it("sets an answer at the top of a box asked for by the line above it", async () => {
  const a = await filled();
  const r = runsOf(a, "Mornings only.")[0];
  const size = a.get("Mornings only.")?.size ?? 0;
  if (r === undefined) throw new Error("no answer");
  const above = BELOW.y1 - (r.y + (CAP * size) / 1000);
  const below = r.y - (DESCENT * size) / 1000 - BELOW.y0;
  expect(above).toBeGreaterThan(0);
  expect(above).toBeLessThan(below);
});
