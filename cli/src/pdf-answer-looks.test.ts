// An answer written into a form with no fields looks written in by hand: its text keeps from its box's sides a share
// of the box's smaller side, which gives way before the text is set smaller, a short value in a box sized for a few
// characters sits in its middle, and a long value wraps at words into lines of about even length.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

type Box = readonly [number, number, number, number];
const NAME: Box = [172, 700, 532, 724];
const NOTES: Box = [172, 660, 532, 700];
const APPLES: Box = [172, 572, 232, 588];

const text = (x: number, y: number, s: string): string => `BT /F1 10 Tf ${x} ${y} Td (${s}) Tj ET`;
const rule = ([a, b, c, d]: readonly [number, number, number, number]): string =>
  `${a} ${b} m ${c} ${d} l S`;

/** A Letter page that prints two answer boxes in a ruled table, the second two lines high, and a ranked column. */
function form(): Uint8Array {
  const drawn = [
    "0 0 0 RG 0.75 w",
    ...[724, 700, 660].map((y) => rule([72, y, 532, y])),
    ...[72, 172, 532].map((x) => rule([x, 660, x, 724])),
    ...[604, 588, 572, 556].map((y) => rule([72, y, 232, y])),
    ...[72, 172, 232].map((x) => rule([x, 556, x, 604])),
  ];
  const words = [
    text(76, 708, "Full name"),
    text(76, 688, "Anything else?"),
    text(76, 592, "Site"),
    text(176, 592, "Rank"),
    text(76, 576, "Apples"),
    text(76, 560, "Pears"),
  ];
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
    stream("", [...drawn, ...words].join("\n")),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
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

interface Written {
  readonly rect: Box;
  readonly size: number;
  /** Each line the drawing sets, at its x in the page's space. */
  readonly lines: readonly { readonly x: number; readonly s: string }[];
}

/** The answer whose text is `contents`, as the saved file's last definition of each object holds it. */
function answer(file: string, contents: string): Written | null {
  const objects = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    objects.set(Number(m[1]), m[2] ?? "");
  for (const body of objects.values()) {
    if (!/\/Subtype\s*\/FreeText\b/u.test(body) || !body.includes(`/Contents (${contents})`))
      continue;
    const ap = /\/AP\s*<<\s*\/N\s+(\d+)\s+0\s+R/u.exec(body)?.[1];
    const rect = (/\/Rect\s*\[([^\]]*)\]/u.exec(body)?.[1] ?? "").trim().split(/\s+/u).map(Number);
    const drawing = /stream\r?\n([\s\S]*?)\r?\nendstream/u.exec(objects.get(Number(ap)) ?? "")?.[1];
    const x0 = rect[0] ?? 0;
    return {
      rect: [x0, rect[1] ?? 0, rect[2] ?? 0, rect[3] ?? 0],
      size: Number(/\/Helv\s+([\d.]+)\s+Tf/u.exec(body)?.[1] ?? "0"),
      lines: [...(drawing ?? "").matchAll(/1 0 0 1 ([\d.-]+) [\d.-]+ Tm \((.*?)\) Tj/gu)].map(
        (m) => ({ x: x0 + Number(m[1]), s: m[2] ?? "" }),
      ),
    };
  }
  return null;
}

/** Helvetica's width of "2", in thousandths of its size (its AFM). */
const TWO = 556;
/** Helvetica's widths in thousandths (its AFM) of the characters the count column's answers use. */
const WIDTHS: Readonly<Record<string, number>> = { ",": 278, A: 667, B: 667 };
const widthOf = (s: string, size: number): number =>
  (Array.from(s).reduce((n, c) => n + (WIDTHS[c] ?? TWO), 0) * size) / 1000;
const LONG =
  "I would be glad to take a raised bed instead of a half plot if one is offered, as it would be easier on my knee.";

it("writes each answer as a person filling the form would: padded, a rank centred, a long value in even lines", async () => {
  const file = written("Form.pdf", form());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  setValues(file, { "Full name": "Ellen Marshwood", "Apples · Rank": "2", "Anything else?": LONG });
  const said = await runAo(["save", file], {});
  expect(said.text).not.toMatch(/not written/iu);
  expect(said.exit).toBe(0);

  // Text keeps from the box's left side a share of its height, at least a fifth, and no more than its size.
  const name = answer(file, "Ellen Marshwood");
  const nameLeft = (name?.lines[0]?.x ?? 0) - NAME[0];
  expect(nameLeft).toBeGreaterThanOrEqual((NAME[3] - NAME[1]) / 5);
  expect(nameLeft).toBeLessThanOrEqual(name?.size ?? 0);

  // A figure in a column's cell sits in the cell's middle.
  const rank = answer(file, "2");
  const mid = (rank?.lines[0]?.x ?? 0) + (TWO * (rank?.size ?? 0)) / 2000;
  expect(Math.abs(mid - (APPLES[0] + APPLES[2]) / 2)).toBeLessThan(0.5);

  // A long value wraps at words into lines of about even length, padded as the short ones are.
  const notes = answer(file, LONG);
  const lengths = notes?.lines.map((l) => l.s.length) ?? [];
  expect(lengths.length).toBe(2);
  expect(Math.min(...lengths)).toBeGreaterThanOrEqual(0.8 * Math.max(...lengths));
  expect((notes?.lines[0]?.x ?? 0) - NOTES[0]).toBeGreaterThanOrEqual((NOTES[3] - NOTES[1]) / 5);
});

/** Answer boxes taller than wide in a count column, each labelled at 10 pt: its label, its corners, its answer. */
const COLUMN: readonly (readonly [string, Box, string])[] = [
  ["Quantity", [190, 660, 224, 696], "1,250"],
  ["Units", [190, 600, 210, 624], "12"],
  ["Code", [190, 552, 220, 582], "AB1"],
  ["Bay", [190, 488, 210, 528], "3"],
];

it("keeps an answer at the printed text's size in a box taller than wide, its padding giving way first", async () => {
  const drawn = COLUMN.flatMap(([label, [x0, y0, x1, y1]]) => [
    text(72, (y0 + y1) / 2 - 3.5, label),
    `${x0} ${y0} ${x1 - x0} ${y1 - y0} re S`,
  ]);
  const file = written(
    "Count.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R >>",
      "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
      stream("", ["0.75 w", ...drawn].join("\n")),
      "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ]),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  setValues(file, Object.fromEntries(COLUMN.map(([label, , value]) => [label, value])));
  const said = await runAo(["save", file], {});
  expect(said.text).not.toMatch(/not written/iu);
  expect(said.exit).toBe(0);
  // Each answer fits its box at the labels' 10 pt with 3 pt to each side, so no padding sets it smaller.
  for (const [label, [x0, , x1], value] of COLUMN) {
    expect(x1 - x0 - widthOf(value, 10), label).toBeGreaterThanOrEqual(6);
    const a = answer(file, value);
    expect(a?.size, label).toBe(10);
    const left = a?.lines[0]?.x ?? 0;
    expect(left, label).toBeGreaterThanOrEqual(x0);
    expect(left + widthOf(value, 10), label).toBeLessThanOrEqual(x1);
  }
});
