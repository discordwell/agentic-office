// A save of more cells than a call takes arguments, a new sheet of 4,400 row lines of 30 cells, is written whole: no
// step of the save hands all its edits to one call at once, which overflows the stack.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const ROWS = 4400;
const COLS = 30;
/** No renderer, and time for the whole save on a busy machine. */
const ENV = { PATH: "", AO_LIMIT_S: "600" };

/** The last column's letters: COLS is under 52. */
const LAST = `A${String.fromCharCode(64 + COLS - 26)}`;

/** A new sheet's file: a block of a header row and rows of a code and numbers. */
function sheetText(): string {
  const lines = [
    "# Grid: empty",
    `## A1:${LAST}${ROWS}: a row a line, its cells in columns A to ${LAST} · header row 1`,
    `1 | ${Array.from({ length: COLS }, (_, k) => `h${k + 1}`).join(" | ")}`,
  ];
  for (let r = 2; r <= ROWS; r++) {
    const numbers = Array.from({ length: COLS - 1 }, (_, k) => String((r * (k + 2)) % 997));
    lines.push(`${r} | K${r} | ${numbers.join(" | ")}`);
  }
  return `${lines.join("\n")}\n`;
}

it(
  "writes a new sheet of 132,001 cells in one save",
  async () => {
    const file = join(dirname(written("seed.txt", new Uint8Array())), "Sieve.xlsx");
    expect((await runAo(["new", file], ENV)).exit).toBe(0);
    const folder = `${file}.ao`;
    writeFileSync(join(folder, "book.md"), `${readFileSync(join(folder, "book.md"), "utf8")}Grid\n`);
    writeFileSync(join(folder, "sheets/Grid.md"), sheetText());
    // The command line prints a fault as `ao: ` and its message, with exit 2.
    const saved = await runAo(["save", file], ENV).catch((e: unknown) => ({
      exit: 2,
      text: `ao: ${String(e)}`,
    }));
    const m = modelOf(new Uint8Array(readFileSync(file)));
    const grid =
      typeof m === "string" ? undefined : m.model.sheets.find((s) => s.name === "Grid");
    expect({
      exit: saved.exit,
      first: saved.text.split("\n")[0],
      last: grid?.cells.get(ROWS, COLS)?.cached,
    }).toEqual({
      exit: 0,
      first: "Saved Sieve.xlsx: 132001 changes written. Its pages are not drawn.",
      last: { kind: "number", n: (ROWS * COLS) % 997 },
    });
  },
  300_000,
);
