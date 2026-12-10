// An answer written into a form with no fields wraps as a hand writes it: on one line where it fits its box, however
// tall the box; else broken at the last comma that fits, as an address is written, unless that takes more lines than
// breaking at spaces.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { pageAnswers } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const text = (x: number, y: number, s: string): string =>
  `0 g BT /F1 10 Tf ${x} ${y} Td (${s}) Tj ET`;
const label = (x: number, y: number, s: string): string =>
  `0 g BT /F2 9 Tf ${x} ${y} Td (${s}) Tj ET`;
const rule = (a: number, b: number, c: number, d: number): string => `${a} ${b} m ${c} ${d} l S`;

/**
 * Each label, at 9 pt bold on the first line of its row, and the row's top and foot: the answer column runs from x 172
 * to 352, so a 10 pt answer has about 170 pt across, and each row holds two lines or more.
 */
const ROWS: readonly (readonly [string, number, number])[] = [
  ["Tenant", 724, 688],
  ["Reply", 688, 640],
  ["Address", 640, 592],
  ["Plans", 592, 544],
];

function form(): Uint8Array {
  const drawn = [
    "0 0 0 RG 0.75 w",
    ...[724, 688, 640, 592, 544].map((y) => rule(72, y, 352, y)),
    ...[72, 172, 352].map((x) => rule(x, 544, x, 724)),
    "72 452 280 48 re S",
  ];
  const words = [
    text(72, 760, "Fill this in and hand it to the yard office on any weekday."),
    text(72, 746, "We write back within a week with a key and a gate code."),
    ...ROWS.map(([s, top]) => label(77, top - 10, s)),
    text(72, 512, "Other notes for the office?"),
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

const VALUES: Readonly<Record<string, string>> = {
  Tenant: "Petrov, A.",
  Reply: "Yes, thank you, all fine.",
  Address: "Unit 9 Larchmont Yard, Quarry Lane, Eastholm",
  Plans: "Yes, beans in the long bed and leeks by the shed door",
  "Other notes": "Evenings only, thanks.",
};

/** Each answer's lines as written into the page, by its value. */
async function linesWritten(): Promise<ReadonlyMap<string, readonly string[]>> {
  const file = written("Yard.pdf", form());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const path = join(`${file}.ao`, "fields.md");
  const lines = readFileSync(path, "utf8")
    .split("\n")
    .map((l) => {
      const key = Object.keys(VALUES).find((w) => l.startsWith("{") && l.includes(w));
      return key === undefined ? l : `${l.slice(0, l.lastIndexOf(":") + 1)} ${VALUES[key] ?? ""}`;
    });
  writeFileSync(path, lines.join("\n"));
  const said = await runAo(["save", file], {});
  expect(said.text).not.toMatch(/not written/iu);
  expect(said.exit).toBe(0);
  return new Map(pageAnswers(file).map((a) => [a.text, a.runs.map((r) => r.s)]));
}

it("keeps a value with commas on one line where it fits its box, however tall the box", async () => {
  const a = await linesWritten();
  expect(
    ["Petrov, A.", "Yes, thank you, all fine.", "Evenings only, thanks."].map((v) => a.get(v)),
  ).toEqual([["Petrov, A."], ["Yes, thank you, all fine."], ["Evenings only, thanks."]]);
});

it("breaks a value too wide for its box at the last comma that fits", async () => {
  // About 164 pt up to the second comma, about 208 pt in all.
  const a = await linesWritten();
  expect(a.get("Unit 9 Larchmont Yard, Quarry Lane, Eastholm")).toEqual([
    "Unit 9 Larchmont Yard, Quarry Lane,",
    "Eastholm",
  ]);
});

it("breaks at spaces where a break at the comma would take another line", async () => {
  // About 241 pt: two lines broken at spaces, three after "Yes,".
  const value = "Yes, beans in the long bed and leeks by the shed door";
  const lines = (await linesWritten()).get(value) ?? [];
  expect(lines).toHaveLength(2);
  expect(lines[0]).not.toBe("Yes,");
  expect(lines.join(" ")).toBe(value);
});
