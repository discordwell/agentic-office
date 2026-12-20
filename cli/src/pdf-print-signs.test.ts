// A printed note draws the signs of school and office arithmetic: π, the minus sign, ≤, ≥ and √, which Helvetica's
// WinAnsiEncoding has no code for, in Symbol, a font every viewer has as it has Helvetica; ×, ÷, ², ³, ° and ± in
// Helvetica. A sign neither font draws is refused, as before.
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage, printedNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const sums = (): Uint8Array =>
  letterPage([
    "0 g BT /F1 10 Tf 72 700 Td (4. What is the area of a circle of radius 2.5 m?) Tj ET",
    "0 g BT /F1 10 Tf 72 640 Td (5. Subtract 23 from 17.) Tj ET",
  ]);

/** The characters a code stands for in WinAnsiEncoding beyond ASCII, as far as the test's notes use them. */
const WIN_ANSI: Readonly<Record<number, string>> = {
  0o327: "×",
  0o367: "÷",
  0o262: "²",
  0o263: "³",
  0o260: "°",
  0o261: "±",
};
/** The characters a code stands for in Symbol's built-in encoding, as far as the test's notes use them. */
const SYMBOL: Readonly<Record<number, string>> = {
  0x70: "π",
  0x2d: "−",
  0xa3: "≤",
  0xb3: "≥",
  0xd6: "√",
};

/** A literal string's bytes: its escapes undone. */
function bytesOf(literal: string): number[] {
  const out: number[] = [];
  for (let k = 0; k < literal.length; k++) {
    const c = literal[k] ?? "";
    if (c !== "\\") out.push(c.charCodeAt(0));
    else if (/[0-7]/u.test(literal[k + 1] ?? "")) {
      const oct = /^[0-7]{1,3}/u.exec(literal.slice(k + 1))?.[0] ?? "0";
      out.push(Number.parseInt(oct, 8));
      k += oct.length;
    } else out.push((literal[++k] ?? "").charCodeAt(0));
  }
  return out;
}

/** What a drawing shows, line by line: each string read in the font set before it, /Helv or /Sym. */
function shownText(drawing: string): string[] {
  return drawing
    .split("\n")
    .filter((l) => l.includes(" Tm "))
    .map((line) => {
      let font = "Helv";
      let out = "";
      for (const m of line.matchAll(/\/(\w+) [\d.]+ Tf|\(((?:\\.|[^\\)])*)\) Tj/gu)) {
        if (m[1] !== undefined) font = m[1];
        else
          out += bytesOf(m[2] ?? "")
            .map((b) => (font === "Sym" ? (SYMBOL[b] ?? "?") : (WIN_ANSI[b] ?? String.fromCharCode(b))))
            .join("");
      }
      return out;
    });
}

it("draws π, the minus sign and the other signs of arithmetic, π and the minus in Symbol", async () => {
  const file = written("Arith.pdf", sums());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const note = "Use π × 2.5² = 19.6 m²: 17 − 23 = −6, x ≤ 3, y ≥ 1, √9 = 3, 6 ÷ 2 = 3, ±0.5 °C.";
  addNotes(file, [`printed on page 1 "4. What is the area": ${note}`]);
  const saved = await runAo(["save", file], {});
  expect(saved.text).not.toMatch(/cannot draw/u);
  expect(saved.exit).toBe(0);
  const notes = printedNotes(file);
  expect(notes.length).toBe(1);
  expect(shownText(notes[0]?.drawing ?? "").join(" ")).toBe(note);
  expect(readFileSync(file, "latin1")).toMatch(/\/BaseFont\s*\/Symbol\b/u);
});

it("refuses a printed note holding a sign neither Helvetica nor Symbol draws", async () => {
  const file = written("Arith.pdf", sums());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  addNotes(file, ['printed on page 1 "5. Subtract 23": The cube root ∛27 is 3.']);
  const saved = await runAo(["save", file], {});
  expect(saved.text).toMatch(/holds "∛", which a printed note's font cannot draw/u);
  expect(printedNotes(file).length).toBe(0);
});
