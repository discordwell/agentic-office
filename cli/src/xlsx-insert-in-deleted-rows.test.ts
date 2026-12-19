// Rows a save deletes with a row inserted among them, by removed row lines or by a delete line: both are written, the
// new row in the deleted rows' place, its formula column filled. A `+ |` row typing its own formula in a column whose
// rows hold one formula is refused in the folder's words, with what to write, and no call's data.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const sheetPath = (file: string): string => join(`${file}.ao`, "sheets/Sheet1.md");

/** Chores, their hours, C each one's cost, =B*10, and a total row. */
async function book(): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Tilth.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const chores = [
    ["dibble", 2],
    ["sift", 1],
    ["tamp", 4],
    ["riddle", 3],
    ["hoick", 2],
  ] as const;
  const lines = [
    "A1: Chore",
    "B1: Hours",
    "C1: Cost",
    ...chores.flatMap(([name, hours], k) => [`A${k + 2}: ${name}`, `B${k + 2}: ${hours}`]),
    "C2:C6: =B2*10",
    "A7: Total",
    "B7: =SUM(B2:B6)",
    "C7: =SUM(C2:C6)",
  ];
  writeFileSync(sheetPath(file), `${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect((await runAo(["close", file], NO_RENDERER)).exit).toBe(0);
  await runAo(["open", file], NO_RENDERER);
  return file;
}

/** Rows 2 to 6 as saved: each cell's value, or its formula as stored with its value. */
function saved(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return [2, 3, 4, 5, 6].map((row) =>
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

/** The sheet file with sift's and tamp's row lines replaced by `lines`, then saved. */
async function replaced(file: string, lines: string): Promise<{ exit: number; text: string }> {
  const was = readFileSync(sheetPath(file), "utf8");
  const rows = /^3 \| sift .*\n4 \| tamp .*\n/mu;
  expect(was).toMatch(rows);
  writeFileSync(sheetPath(file), was.replace(rows, lines));
  return runAo(["save", file], NO_RENDERER);
}

const PUT = [
  "dibble | 2 | =B2*10 → 20",
  "prick | 5 | =B3*10 → 50",
  "riddle | 3 | =B4*10 → 30",
  "hoick | 2 | =B5*10 → 20",
  "Total | =SUM(B2:B5) → 12 | =SUM(C2:C5) → 120",
];

it.each([
  ["their lines removed", "insert 1 row after 3\nA4: prick\nB4: 5\n"],
  ["a delete line", "delete rows 3 to 4\ninsert 1 row after 3\nA4: prick\nB4: 5\n"],
])("writes rows deleted by %s and a row inserted among them, in their place", async (_, lines) => {
  const file = await book();
  const r = await replaced(file, lines);
  expect({ exit: r.exit, refused: r.text.includes("Not written"), rows: saved(file) }).toEqual({
    exit: 0,
    refused: false,
    rows: PUT,
  });
});

it("refuses a new row's own formula in a formula column in the folder's words", async () => {
  const file = await book();
  const was = readFileSync(sheetPath(file), "utf8");
  writeFileSync(sheetPath(file), was.replace(/^(3 \| sift .*\n)/mu, "$1+ | prick | 5 | =B4*5\n"));
  const r = await runAo(["save", file], NO_RENDERER);
  const why = r.text.split("\n").find((l) => l.includes("not written")) ?? "";
  expect({
    data: /[{}[\]]|sheet\.insert|options/u.test(why),
    says: why.includes("Cost") && why.includes("=B2*10") && why.includes("`→`"),
  }).toEqual({ data: false, says: true });
});
