// Under an insert line, a new row's cell line and then its row line both fill the new row when the folder's own line
// for the row of that number still follows: the save writes them, and that following line stays the moved row's own,
// not a second line for its number. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** Mews gear: each piece, how many, and in C twice that, =B*2; then a total row. */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Mews.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const gear = [
    ["creance", 2],
    ["lure", 1],
    ["bewit", 4],
    ["swivel", 3],
  ] as const;
  const lines = [
    "A1: Gear",
    "B1: Pieces",
    "C1: Spares",
    ...gear.flatMap(([name, n], k) => [`A${k + 2}: ${name}`, `B${k + 2}: ${n}`]),
    "C2:C5: =B2*2",
    "A6: Total",
    "B6: =SUM(B2:B5)",
  ];
  writeFileSync(sheetPath(file), `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

/** Rows 4 and 5 as saved: each cell's value, or its formula as stored with its value. */
function saved(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [4, 5].map((row) =>
    [1, 2, 3]
      .map((col) => {
        const c = s?.cells.get(row, col);
        const v = c?.cached;
        const shown = v?.kind === "number" ? String(v.n) : v?.kind === "text" ? v.s : "";
        return c?.formula == null ? shown : `=${c.formula.stored} → ${shown}`;
      })
      .join(" | "),
  );
}

it("writes a new row's cell line and its row line, and keeps the moved row's own line its own", async () => {
  const file = await book();
  const was = readFileSync(sheetPath(file), "utf8");
  expect(was).toMatch(/^3 \| lure .*\n4 \| bewit /mu);
  const add = "insert 1 row after 3\nA4: leash\n4 | leash | 6\n";
  writeFileSync(sheetPath(file), was.replace(/^(3 \| lure .*\n)/mu, `$1${add}`));
  const r = await runAo(["save", file], NO_RENDERER);
  expect({
    exit: r.exit,
    second: r.text.includes("a second line"),
    rows: saved(file),
  }).toEqual({
    exit: 0,
    second: false,
    rows: ["leash | 6 | =B4*2 → 12", "bewit | 4 | =B5*2 → 8"],
  });
});
