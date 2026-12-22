// A line the save does not write in the file of a sheet the same save makes stays in the folder as written, as one in
// an old sheet's file does: the sheet is made with the lines it took, the receipt names the file kept to fix, and the
// next save takes the line once it is fixed. A save --close leaves such a folder in place.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const at = (file: string, path: string): string => join(`${file}.ao`, path);
const read = (file: string, path: string): string => readFileSync(at(file, path), "utf8");

/** Sheaf.xlsx opened, with the sheet Chaff added on book.md and its file written as `lines`. */
async function withChaff(lines: readonly string[]): Promise<string> {
  const sheet = new XSheet("Sheaf");
  sheet.line(1, 1, [{ v: "Bushels" }]);
  sheet.line(2, 1, [{ v: 5 }]);
  const file = bookFile("Sheaf.xlsx", [sheet]);
  await runAo(["open", file], NO_RENDERER);
  writeFileSync(at(file, "book.md"), `${read(file, "book.md").trimEnd()}\nChaff\n`);
  writeFileSync(at(file, "sheets/Chaff.md"), `${lines.join("\n")}\n`);
  return file;
}

describe("a line not written in a new sheet's file", () => {
  it("stays as written, beside the lines the save wrote and laid out", async () => {
    const file = await withChaff(["A1: Winnowed", "A2: =Sheaf!A2*2", "A3: =", "B3: =SUM("]);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(saved.text).toMatch(
      /The lines not written are kept as you wrote them, to fix, and the rest laid out anew .*sheets\/Chaff\.md/u,
    );
    const chaff = read(file, "sheets/Chaff.md");
    expect(chaff).toMatch(/^A3: =$/mu);
    expect(chaff).toMatch(/^B3: =SUM\($/mu);
    expect(chaff).toMatch(/^A1: Winnowed$/mu);
    expect(chaff).toMatch(/^A2: =Sheaf!A2\*2 → 10$/mu);
  });

  it("is taken by the next save once fixed", async () => {
    const file = await withChaff(["A1: Winnowed", "A3: =", "B3: =SUM("]);
    await runAo(["save", file], NO_RENDERER);
    const fixed = read(file, "sheets/Chaff.md")
      .replace(/^A3: =$/mu, "A3: =Sheaf!A2+1")
      .replace(/^B3: =SUM\($/mu, "B3: =SUM(Sheaf!A2,1)");
    writeFileSync(at(file, "sheets/Chaff.md"), fixed);
    const again = await runAo(["save", file], NO_RENDERER);
    expect(again.exit).toBe(0);
    expect(again.text).not.toMatch(/Not written|Kept as you wrote them/u);
    const chaff = read(file, "sheets/Chaff.md");
    expect(chaff).toMatch(/^A3: =Sheaf!A2\+1 → 6$/mu);
    expect(chaff).toMatch(/^B3: =SUM\(Sheaf!A2,1\) → 6$/mu);
  });

  it("is taken into the columns of its table where it is a row of one that starts further right", async () => {
    const file = await withChaff(["## C2:E4: a row a line · header row 2", "2 | Quern | Bushels | Grists", "3 | Rynd | 5 | =D3*2", "4 | Metate | 7 | =D4*("]);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(1);
    writeFileSync(at(file, "sheets/Chaff.md"), read(file, "sheets/Chaff.md").replace("=D4*(", "=D4*2"));
    const again = await runAo(["save", file], NO_RENDERER);
    expect(again.exit, again.text).toBe(0);
    const chaff = read(file, "sheets/Chaff.md");
    expect(chaff).toMatch(/^C4: Metate$/mu);
    expect(chaff).toMatch(/^D4: 7$/mu);
    expect(chaff).not.toMatch(/^[AB]4:/mu);
  });

  it("keeps the folder in place on a save --close", async () => {
    const file = await withChaff(["A1: Winnowed", "A3: ="]);
    const saved = await runAo(["save", file, "--close"], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(existsSync(`${file}.ao`)).toBe(true);
    expect(read(file, "sheets/Chaff.md")).toMatch(/^A3: =$/mu);
  });

  it("stays as written in an old sheet's file, as before", async () => {
    const file = await withChaff(["A1: Winnowed"]);
    await runAo(["save", file], NO_RENDERER);
    writeFileSync(at(file, "sheets/Sheaf.md"), `${read(file, "sheets/Sheaf.md").trimEnd()}\nB2: =SUM(\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect(saved.exit).toBe(1);
    expect(read(file, "sheets/Sheaf.md")).toMatch(/^B2: =SUM\($/mu);
  });
});
