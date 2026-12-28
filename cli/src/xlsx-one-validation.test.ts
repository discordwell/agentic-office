// A cell takes one validation: Excel repairs a file that gives it two, by taking validations out. Whatever a save does
// to a workbook's drop-down lists, no two of them hold one cell after it, and a line that would is named with the list
// that stands there. The lists are read from the saved file.
import { readFileSync, readdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { formatA1 } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const AYE = "takes one of: Aye, Nay";
const TIDE = "takes one of: Ebb, Flood";

/** Sheet "Wherries", rows 2 to 9, with a list of Aye and Nay on `aye` and one of Ebb and Flood on `tide`, opened. */
async function opened(aye: string, tide: string): Promise<string> {
  const s = new XSheet("Wherries");
  s.line(1, 1, [{ v: "Wherry" }, { v: "Creels" }, { v: "Moored" }, { v: "Tide" }]);
  for (let row = 2; row <= 9; row++) s.line(row, 1, [{ v: `Wherry ${row}` }, { v: row }]);
  s.validations.push({ sqref: aye, type: "list", formula1: '"Aye,Nay"' });
  s.validations.push({ sqref: tide, type: "list", formula1: '"Ebb,Flood"' });
  const file = bookFile("Wherries.xlsx", [s]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

/** The lists of the saved file, each as its cells and its choices. */
function lists(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return (m.model.sheets[0]?.validations ?? []).map(
    (v) => `${v.at.map((a) => formatA1(a, null)).join(" ")} ${v.formula1}`,
  );
}

/** format.md with `lines` in the place of its validation lines, saved. */
async function savedWith(file: string, lines: readonly string[]): Promise<{ text: string; exit: number }> {
  const format = join(`${file}.ao`, "format.md");
  const was = readFileSync(format, "utf8").split("\n");
  const at = was.findIndex((l) => l.startsWith("validation "));
  const rest = was.filter((l) => !l.startsWith("validation "));
  writeFileSync(format, rest.toSpliced(at, 0, ...lines).join("\n"));
  return runAo(["save", file], NO_RENDERER);
}

describe("a drop-down list on cells another list holds", () => {
  it("is not grown there by a second line with its own choices", async () => {
    const file = await opened("C2:C9", "D2:D9");
    const s = await savedWith(file, [`validation C2:C9: ${AYE}`, `validation D2:D9: ${TIDE}`, `validation D4:D6: ${AYE}`]);
    expect(lists(file)).toEqual(['C2:C9 "Aye,Nay"', 'D2:D9 "Ebb,Flood"']);
    expect(s.exit).toBe(1);
    expect(s.text).toMatch(
      /validation D4:D6: takes one of: Aye, Nay: D2:D9 has a validation already, `validation D2:D9: takes one of: Ebb, Flood`, and a cell takes one/u,
    );
  });

  it("is not moved there, and the other line of the save is written", async () => {
    const file = await opened("C2:C9", "D2:D9");
    const s = await savedWith(file, [`validation C2:C9 D9: ${AYE}`, `validation D2:D9: ${TIDE}, Slack`]);
    expect(lists(file)).toEqual(['C2:C9 "Aye,Nay"', 'D2:D9 "Ebb,Flood,Slack"']);
    expect(s.exit).toBe(1);
    expect(s.text).toContain("D2:D9 has a validation already");
  });

  it("takes the cells the other gives up in the same save", async () => {
    const file = await opened("C2:C9", "D2:D9");
    const s = await savedWith(file, [
      `validation C2:C9 D9: ${AYE}`,
      `validation D2:D5: ${TIDE}`,
      "validation D6:D8: takes one of: Neap, Spring",
    ]);
    expect(lists(file)).toEqual(['C2:C9 D9 "Aye,Nay"', 'D2:D5 "Ebb,Flood"', 'D6:D8 "Neap,Spring"']);
    expect(s.exit).toBe(0);
  });

  it("stays off them when a formula filled down goes on under it", async () => {
    const file = await opened("C2:C4", "C7:C8");
    const dir = join(`${file}.ao`, "sheets");
    const sheet = join(dir, readdirSync(dir).find((n) => n.endsWith(".md")) ?? "");
    writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\nC5:C9: =IF(B5>5,"Aye","Nay")\n`);
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
    expect(lists(file)).toEqual(['C2:C6 C9 "Aye,Nay"', 'C7:C8 "Ebb,Flood"']);
  });
});
