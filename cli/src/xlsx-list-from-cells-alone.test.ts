// A drop-down list written by its cells alone, `validation C2:C9: (from A2:A4)`, is the list format.md's own first lines
// offer in that short form: it is made as `takes one of: (from A2:A4)` is, where it was refused as a rule no line makes.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Each validation of the saved workbook's first sheet: its cells' columns and rows, its type and what it reads. */
function lists(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return (m.model.sheets[0]?.validations ?? []).map(
    (v) => `${v.at.map((a) => `${a.left}:${a.top}-${a.bottom}`).join(" ")} ${v.type} ${v.formula1}`,
  );
}

it("makes the list, and its line changed to other cells in the same form changes it", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Trugs.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(
    join(`${file}.ao`, "sheets/Sheet1.md"),
    "1 | Fruit | Row | Pick\n2 | Quince | 1\n3 | Medlar | 2\n4 | Damson | 3\n5 | Sloe | 4\n",
  );
  const format = join(`${file}.ao`, "format.md");
  appendFileSync(format, "\n## Sheet1\nvalidation C2:C9: (from A2:A4)\n");
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(lists(file)).toEqual(["3:2-9 list $A$2:$A$4"]);
  expect(saved.exit, saved.text).toBe(0);

  const text = readFileSync(format, "utf8");
  writeFileSync(format, text.replace(/^validation C2:C9: .*$/mu, "validation C2:C9: (from A2:A5)"));
  const changed = await runAo(["save", file], NO_RENDERER);
  expect(lists(file)).toEqual(["3:2-9 list $A$2:$A$5"]);
  expect(changed.exit, changed.text).toBe(0);
});
