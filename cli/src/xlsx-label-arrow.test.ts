// A formula's line ends with the folder's " →" before its value. Words written over the formula with the arrow left
// at the end are written without it, and the receipt says so; text kept as text with ' keeps an arrow it ends with,
// and the folder shows it so again. Read from the saved file and the folder.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("writes words left before the folder's arrow without it, and keeps an arrow kept as text", async () => {
  const s = new XSheet("Wheelhouse");
  s.put(1, 1, { v: "Pots thrown" });
  s.put(1, 2, { v: 30 });
  s.put(2, 1, { f: 'CONCAT("Turned: ",B1)', v: "Turned: 30" });
  const file = bookFile("Slipware.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Wheelhouse.md");
  const laid = readFileSync(path, "utf8");
  expect(laid).toMatch(/^A2: =CONCAT\("Turned: ",B1\) → Turned: 30$/mu);
  writeFileSync(
    path,
    `${laid.replace(/^A2: .*$/mu, "A2: Pots thrown this week →").trimEnd()}\nA3: 'Turn over →\n`,
  );
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).toContain(
    'A2 is written as "Pots thrown this week", without the " →" at the line\'s end',
  );
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const texts = [2, 3].map((row) => {
    const c = m.model.sheets[0]?.cells.get(row, 1)?.cached;
    return c?.kind === "text" ? c.s : "(none)";
  });
  expect(texts).toEqual(["Pots thrown this week", "Turn over →"]);
  expect(readFileSync(path, "utf8")).toMatch(/^A3: 'Turn over →$/mu);
});
