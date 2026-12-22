// ao check on cells that show how a program writes a value and not how a person does.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

type Typed = NonNullable<XCell["v"]>;
/** Sheet "Kilns": a kiln a row with its shelves and a note. */
function book(rows: readonly (readonly [Typed, Typed])[], name = "Kilns"): string {
  const s = new XSheet(name);
  s.line(1, 1, [{ v: "Kiln" }, { v: "Shelves" }, { v: "Note" }]);
  for (const [k, [shelves, note]] of rows.entries()) s.line(k + 2, 1, [{ v: `Kiln ${k + 1}` }, { v: shelves }, { v: note }]);
  return bookFile("Kilns.xlsx", [s]);
}

it("names the lists, days, codes and words for no value that a program left in cells, but not a person's own or the old file's", async () => {
  const check = async (now: string, ...old: string[]): Promise<string[]> =>
    (await runAo(["check", now, ...old.flatMap((o) => ["--against", o])], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- ") && l.includes("program"));
  const left = (name?: string): string =>
    book([[8, "fired with: ['larch', 'alder']"], [9, "datetime.date(2026, 5, 4)"], ["None", "Door relined"], [10, "nan"], [7, "Door cracked\\nMend it"]], name);
  const clean = (): string => book([[8, "None"], [9, "fired with [see page 2]"], [10, "None"], [7, "drawn in D:\\kilns\\new"], [6, "Nan's own"]]);
  for (const lines of [await check(left()), await check(left(), clean())]) {
    expect(lines).toHaveLength(1);
    expect(lines[0]).toContain('sheet "Kilns", C2 to C3, B4 and C5 to C6: 5 cells show');
    expect(lines[0]).toContain("\"['larch', 'alder']\"");
  }
  expect(await check(left(), left())).toEqual([]);
  expect(await check(left("Python notes"))).toEqual([]);
  expect(await check(clean())).toEqual([]);
});
