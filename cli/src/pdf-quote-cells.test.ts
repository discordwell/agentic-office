// pages/NN.md prints a table's row as its cells joined by " | ", and its rows joined by " · ". A note on words copied
// from that line, across cells of one row or across rows, is written on those words: its mark covers each cell's words
// it quotes, and nothing between them. A quote a table holds in several cells is refused with each place named by its
// row's first cell, so the right one can be picked.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** Courier: every character is 0.6 of the size across (its AFM), so the test knows where each one sits. */
const SIZE = 10;
const CHAR = 0.6 * SIZE;
/** Each column's left rule; a cell's words start 4 points right of it. */
const COLUMNS = [72, 252, 360];
const RIGHT = 468;
const ROW = 18;
const TOP = 700;
const ROWS = [
  ["Pigment", "Fade (h)", "Crazing"],
  ["Quince red", "12", "0.4"],
  ["Ochre wash", "9", "0.4"],
  ["Celadon green", "12", "0.7"],
];

/** Where cell (row, column)'s words start and end across, and its row's bottom and top. */
const cellAt = (row: number, column: number) => {
  const x = (COLUMNS[column] ?? 0) + 4;
  const words = ROWS[row]?.[column] ?? "";
  return { x0: x, x1: x + words.length * CHAR, y0: TOP - (row + 1) * ROW, y1: TOP - row * ROW };
};

/** A Letter page with a ruled table of ROWS, each cell's words a text object of its own. */
function trials(): Uint8Array {
  const ops = ["BT /F1 14 Tf 72 740 Td (Fade trials) Tj ET", "0 G 0.5 w"];
  ROWS.forEach((cells, r) => {
    const bottom = TOP - (r + 1) * ROW;
    ops.push(`72 ${bottom} ${RIGHT - 72} ${ROW} re S`);
    cells.forEach((words, c) => {
      if (c > 0) ops.push(`${COLUMNS[c]} ${bottom} m ${COLUMNS[c]} ${bottom + ROW} l S`);
      ops.push(`BT /F1 ${SIZE} Tf ${cellAt(r, c).x0} ${bottom + 5} Td (${words}) Tj ET`);
    });
  });
  ops.push("BT /F1 10 Tf 72 600 Td (Each sample was fired twice.) Tj ET");
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
    stream("", ops.join("\n")),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>",
  ]);
}

type Box = { readonly x0: number; readonly y0: number; readonly x1: number; readonly y1: number };

/** Each quad of the saved file's one highlight or underline, as its corners' extent; none when it has none. */
function quadsOf(file: string): Box[] {
  const text = readFileSync(file, "latin1");
  const numbers = /\/QuadPoints\s*\[([^\]]*)\]/u.exec(text)?.[1]?.trim().split(/\s+/u).map(Number);
  const out: Box[] = [];
  for (let i = 0; numbers !== undefined && i + 7 < numbers.length; i += 8) {
    const xs = [0, 2, 4, 6].map((k) => numbers[i + k] ?? 0);
    const ys = [1, 3, 5, 7].map((k) => numbers[i + k] ?? 0);
    out.push({ x0: Math.min(...xs), y0: Math.min(...ys), x1: Math.max(...xs), y1: Math.max(...ys) });
  }
  return out;
}

/** True when `quad` covers the words of cell (row, column), within a character, and lies inside its row. */
function covers(quad: Box | undefined, row: number, column: number): boolean {
  const cell = cellAt(row, column);
  if (quad === undefined) return false;
  const across = Math.abs(quad.x0 - cell.x0) < CHAR && Math.abs(quad.x1 - cell.x1) < CHAR;
  return across && quad.y0 >= cell.y0 - 1 && quad.y1 <= cell.y1 + 1;
}

/** Opens the page, adds `line` to notes.md, saves, and gives the save's words and exit code. */
async function saved(file: string, line: string): Promise<{ text: string; exit: number }> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const page = readFileSync(join(`${file}.ao`, "pages", "01.md"), "utf8");
  expect(page).toContain("Quince red | 12 | 0.4 · Ochre wash | 9 | 0.4 · Celadon green");
  const notes = join(`${file}.ao`, "notes.md");
  writeFileSync(notes, `${readFileSync(notes, "utf8").trimEnd()}\n${line}\n`);
  return runAo(["save", file], {});
}

/** As saved, for a line the save writes. */
async function noted(file: string, line: string): Promise<string> {
  const said = await saved(file, line);
  expect(said.text).not.toMatch(/is not on page/u);
  expect(said.exit).toBe(0);
  return said.text;
}

describe("a note quoted across a table's cells as pages/NN.md prints them", () => {
  it("marks the cells of one row it quotes", async () => {
    const file = written("Fade trials.pdf", trials());
    await noted(file, 'highlight on page 1 "9 | 0.4": fades early for its crazing');
    const quads = quadsOf(file);
    expect(quads).toHaveLength(2);
    expect(covers(quads[0], 2, 1)).toBe(true);
    expect(covers(quads[1], 2, 2)).toBe(true);
  });

  it("marks the end of one row and the start of the next, where it quotes across rows", async () => {
    const file = written("Fade trials.pdf", trials());
    await noted(file, 'underline on page 1 "0.4 · Celadon green": the two to fire again');
    const quads = quadsOf(file);
    expect(quads).toHaveLength(2);
    expect(covers(quads[0], 2, 2)).toBe(true);
    expect(covers(quads[1], 3, 0)).toBe(true);
  });
});

describe("a quote that a table holds in several cells", () => {
  it("is refused with each place named by its row's first cell", async () => {
    const file = written("Fade trials.pdf", trials());
    const said = await saved(file, 'highlight on page 1 "0.4": the same crazing');
    expect(said.text).toMatch(/"0\.4" is in 2 places/u);
    expect(said.text).toMatch(/#1 page 1, a table, row "Quince red": "0\.4"/u);
    expect(said.text).toMatch(/#2 page 1, a table, row "Ochre wash": "0\.4"/u);
  });
});
