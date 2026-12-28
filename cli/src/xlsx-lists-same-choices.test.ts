// Two drop-down lists with the same choices read the same on their format.md lines but for their cells. Each line is
// the list on its own cells: new choices on one list's line change that list alone, whichever of the two it is, and a
// line taken out in the same save takes its own list off. The lists are read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const MOORED = "validation C2:C9: takes one of: Yes, No";
const BAILED = "validation E2:E9: takes one of: Yes, No";

/** Sheet "Wherries": a list of Yes and No on C2:C9 and another on E2:E9, opened, its two lines changed, and saved. */
async function saved(lines: readonly string[]): Promise<{ text: string; exit: number; lists: string[] }> {
  const s = new XSheet("Wherries");
  s.line(1, 1, [{ v: "Wherry" }, { v: "" }, { v: "Moored" }, { v: "" }, { v: "Bailed" }]);
  for (const sqref of ["C2:C9", "E2:E9"]) s.validations.push({ sqref, type: "list", formula1: '"Yes,No"' });
  const file = bookFile("Wherries.xlsx", [s]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const format = join(`${file}.ao`, "format.md");
  const was = readFileSync(format, "utf8");
  expect(was).toContain(`${MOORED}\n${BAILED}\n`);
  writeFileSync(format, was.replace(`${MOORED}\n${BAILED}\n`, lines.map((l) => `${l}\n`).join("")));
  const { text, exit } = await runAo(["save", file], NO_RENDERER);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const lists = (m.model.sheets[0]?.validations ?? []).map(
    (v) => `${v.at.map((a) => `${a.left}:${a.top}-${a.bottom}`).join(" ")} ${v.formula1}`,
  );
  return { text, exit, lists };
}

describe("two lists with the same choices", () => {
  it("keep the second as it is when the first's choices change", async () => {
    const s = await saved([`${MOORED}, Mebbe`, BAILED]);
    expect(s.lists).toEqual(['3:2-9 "Yes,No,Mebbe"', '5:2-9 "Yes,No"']);
    expect(s.exit).toBe(0);
    expect(s.text).not.toMatch(/removed|not written/iu);
  });

  it("keep the first as it is when the second's choices change", async () => {
    const s = await saved([MOORED, `${BAILED}, Mebbe`]);
    expect(s.lists).toEqual(['3:2-9 "Yes,No"', '5:2-9 "Yes,No,Mebbe"']);
    expect(s.exit).toBe(0);
    expect(s.text).not.toMatch(/removed|not written/iu);
  });

  it("give one its new choices and take the other off in one save, both said", async () => {
    const s = await saved([`${MOORED}, Mebbe`]);
    expect(s.lists).toEqual(['3:2-9 "Yes,No,Mebbe"']);
    expect(s.text).toMatch(/^- format\.md line \d+: validation C2:C9: takes one of: Yes, No, Mebbe$/mu);
    expect(s.text).toMatch(/the drop-down list of Wherries!E2:E9 is removed/u);
  });

  it("take the first off and give the second its new choices in one save, both said", async () => {
    const s = await saved([`${BAILED}, Mebbe`]);
    expect(s.lists).toEqual(['5:2-9 "Yes,No,Mebbe"']);
    expect(s.text).toMatch(/^- format\.md line \d+: .*validation E2:E9: takes one of: Yes, No, Mebbe$/mu);
    expect(s.text).toMatch(/the drop-down list of Wherries!C2:C9 is removed/u);
  });

  it("give both the same new choices, each its own", async () => {
    const s = await saved([`${MOORED}, Mebbe`, `${BAILED}, Mebbe`]);
    expect(s.lists).toEqual(['3:2-9 "Yes,No,Mebbe"', '5:2-9 "Yes,No,Mebbe"']);
    expect(s.exit).toBe(0);
  });
});
