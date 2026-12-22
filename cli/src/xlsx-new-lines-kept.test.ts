// The lines of new rows and columns that a save cannot write, beside lines it writes: the folder laid out anew holds
// them, in the numbers the rows have then, so that set right and saved again they write what they said, and over no
// row that stands. What the new numbers cannot say, the receipt quotes whole.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const ABOVE = "insert 1 row after 2\nA3: Rudder\nB3: 5\n";

/** A sheet of four rows saved with `under`, lines right below row 4's, and `end`, lines at the file's end. */
async function loft(under: string, end: string) {
  const s = new XSheet("Loft");
  s.line(1, 1, [{ v: "Thing" }, { v: "Since" }, { v: "Pounds" }]);
  ["Rope", "Oar", "Keel", "Sail"].forEach((n, k) => s.line(k + 2, 1, [{ v: n }, { v: 10 * (k + 1) }, { v: 1 }]));
  const file = bookFile("Loft.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Loft.md");
  const read = (): string => readFileSync(path, "utf8");
  writeFileSync(path, `${read().replace(/^(4 \|.*\n)/mu, `$1${under}`)}${end}`);
  const save = () => runAo(["save", file], NO_RENDERER);
  const change = (was: string, now: string): void => writeFileSync(path, read().replace(was, now));
  return { first: await save(), read, save, change };
}

it.each([
  {
    what: "a refused insert line and the lines under it",
    under: "",
    end: `${ABOVE}insert 20000 rows after 4\nA5: Mast\nB5: 7\nC5: =B5*B4\n`,
    held: "insert 20000 rows after 5\nA6: Mast\nB6: 7\nC6: =B6*B5\n",
    fix: ["20000 rows", "1 row"],
    row: "6 | Mast | 7 | =B6*B5 → 210",
  },
  {
    what: "an insert line of no form and the lines under it",
    under: "",
    end: "E1: Seen\ninsert 1 row between 3 and 4\nA4: Mast\nB4: 7\n",
    held: "insert 1 row between 3 and 4\nA4: Mast\nB4: 7\n",
    fix: ["between 3 and 4", "after 3"],
    row: "4 | Mast | 7",
  },
  {
    what: "a new row's line with one cell no save can write",
    under: "+ | Mast | 2031-02-30 | =B4*3\n",
    end: ABOVE,
    held: "5 | Keel | 30 | 1\n+ | Mast | 2031-02-30 | =B5*3\n6 | Sail",
    fix: ["2031-02-30", "7"],
    row: "6 | Mast | 7 | =B5*3 → 90",
  },
  {
    what: "a new row's line too wide for its block, with its note",
    under: "+ | Mast | 7\n+ | Boom | 8 | 3 | 4\n  note on B6: count again\n+ | Gaff | 9\n",
    end: "",
    held: "5 | Mast | 7\n+ | Boom | 8 | 3 | 4\n  note on B6: count again\n6 | Gaff | 9\n",
    fix: ["8 | 3 | 4", "8 | 3"],
    row: "6 | Boom | 8 | 3\n  note on B6 by Agent: count again\n7 | Gaff",
  },
  {
    what: "a cell of one of several new rows",
    under: "+ | Mast | 2031-02-30\n+ | Boom | 8\n",
    end: ABOVE,
    held: "B6: 2031-02-30\n",
    fix: ["2031-02-30", "7"],
    row: "6 | Mast | 7\n7 | Boom | 8\n",
  },
])("$what stay in the folder and write what they say once set right", async ({ under, end, held, fix, row }) => {
  const { first, read, save, change } = await loft(under, end);
  expect(first.exit).toBe(1);
  expect(first.text).toMatch(/lines not written are kept as you wrote them, to fix/u);
  expect(read()).toContain(held);
  change(...(fix as [string, string]));
  const r = await save();
  expect(r.exit, r.text).toBe(0);
  expect(read()).toContain(row);
  for (const stands of ["Rope | 10", "Oar | 20", "Keel | 30", "Sail | 40"]) expect(read()).toContain(stands);
});

it("a new row's line whose formula names a row the save deletes is quoted whole", async () => {
  const words = "the mast that stood behind the old boathouse until the winter of the great flood";
  const { first, read } = await loft(`+ | ${words} | =B3*2\n`, "delete row 3\n");
  expect(first.exit).toBe(1);
  expect(read()).not.toContain(words);
  expect(first.text).toContain(`+ | ${words} | =B3*2`);
});
