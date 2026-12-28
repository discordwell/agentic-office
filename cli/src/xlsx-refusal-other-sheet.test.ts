// A line the core refuses for a cell of one sheet holds back no line of another sheet that writes the cell at the same
// address: the refusal is laid on the line of the sheet it names, and the other sheet's value and look are written.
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

/** A sheet of a header and three rows, a word and a number each. */
function listed(name: string, head: readonly [string, string], rows: readonly [string, number][]): XSheet {
  const s = new XSheet(name);
  s.line(1, 1, [{ v: head[0] }, { v: head[1] }]);
  rows.forEach(([word, n], k) => s.line(k + 2, 1, [{ v: word }, { v: n }]));
  return s;
}

const appended = (path: string, lines: readonly string[]): void =>
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);

it("writes a sheet's cell and its look where another sheet's cell at that address reads itself", async () => {
  const file = bookFile("Garden.xlsx", [
    listed("Pots", ["Pot", "Size"], [["fern", 3], ["moss", 4], ["ivy", 5]]),
    listed("Seeds", ["Seed", "Count"], [["oat", 10], ["rye", 20], ["flax", 30]]),
  ]);
  await runAo(["open", file], NO_RENDERER);
  const folder = `${file}.ao`;
  appended(join(folder, "sheets", "Pots.md"), ["C3: =B3*2"]);
  appended(join(folder, "sheets", "Seeds.md"), ["C3: =C3+B3"]);
  const format = join(folder, "format.md");
  writeFileSync(
    format,
    readFileSync(format, "utf8").replace(/^## Pots$/mu, "## Pots\nC2:C4: number 0.00"),
  );
  const saved = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const c3 = m.model.sheets.find((s) => s.name === "Pots")?.cells.get(3, 3);
  const refused = saved.text.split("\n").filter((l) => l.includes("not written"));
  expect({
    exit: saved.exit,
    head: saved.text.split("\n")[0],
    refused: refused.map((l) => /^- (\S+) line/u.exec(l)?.[1]),
    formula: c3?.formula?.stored ?? null,
    look: /^C2:C4: number 0\.00$/mu.test(readFileSync(format, "utf8")),
  }).toEqual({
    exit: 1,
    head: "Saved Garden.xlsx: 2 changes written, 1 not. Its pages are not drawn.",
    refused: ["sheets/Seeds.md"],
    formula: "B3*2",
    look: true,
  });
});
