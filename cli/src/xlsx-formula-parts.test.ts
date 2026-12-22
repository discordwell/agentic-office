// A formula whose parts do not stand as Excel reads them, "=A2+*B2" or "=1+", is refused with the place it stops being
// one, as a file that holds it is a file Excel repairs; one typed with a second = or with the folder's → before it is the
// formula it says.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

function sheetOf(file: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, "/xl/worksheets/sheet1.xml");
  return read?.ok === true ? read.xml.text : "";
}

/** What a save makes of a sheet of three numbers with these lines typed under them. */
async function typed(...lines: readonly string[]) {
  const file = join(dirname(written("Skeps.txt", new Uint8Array())), "Skeps.xlsx");
  await runAo(["new", file], {});
  const at = join(`${file}.ao`, "sheets", "Sheet1.md");
  writeFileSync(at, `${readFileSync(at, "utf8")}\nA2: 3\nA3: 4\nB2: 5\n${lines.join("\n")}\n`);
  const out = await runAo(["save", file], {});
  return { ...out, xml: sheetOf(file) };
}
const formulaIn = (xml: string, at: string): string | undefined =>
  new RegExp(`<c r="${at}"[^>]*><f>([^<]*)</f>`, "u").exec(xml)?.[1];

describe("a formula with its parts out of place", () => {
  it.each([
    ["=A2+*B2", "no value before it at character 4"],
    ["=1+", "nothing where a value goes at character 3"],
    ["=A2&&A3", "no value before it at character 4"],
    ["=A2 == A3", "no value before it at character 5"],
    ["=SUM(A2:A3)A2", "two values with no operator between them at character 11"],
    ["=(A2+)", "nothing where a value goes at character 5"],
    ['="Skep"A2', "two values with no operator between them at character 7"],
    ["=%5", "no value before it at character 1"],
  ])("%s is refused, and the rest saved", async (formula, why) => {
    const { exit, text, xml } = await typed(`C2: ${formula}`, "C3: 9");
    expect(exit).toBe(1);
    expect(text).toContain(`${formula} is no formula Excel reads`);
    expect(text).toContain(why);
    expect(formulaIn(xml, "C2")).toBeUndefined();
    expect(xml).toMatch(/<c r="C3"[^>]*><v>9<\/v>/u);
  });

  it.each([
    "SUM(A2:A3,-B2)",
    "-A2+-B2",
    "IF(A2&gt;1,,B2)",
    "A2%*B2",
    "SUM((A2,B2))",
    "SUM(A2:B2 B2:B3)",
    "{1,2;3,4}*A2",
    "ROUND( A2 / B2 , 1 )",
    "A2^-1",
  ])("%s, which is one, is written", async (stored) => {
    const { text, xml } = await typed(`C2: =${stored.replaceAll("&gt;", ">")}`);
    expect(text).not.toContain("is no formula Excel reads");
    if (!stored.startsWith("{")) expect(xml).toContain(stored);
  });
});

describe("a formula typed with a mark before it", () => {
  it.each(["= =A2*2", "==A2*2", "→ =A2*2"])("%s is the formula", async (words) => {
    const { exit, text, xml } = await typed(`C2: ${words}`);
    expect(exit, text).toBe(0);
    expect(formulaIn(xml, "C2")).toBe("A2*2");
    expect(xml).toMatch(/<c r="C2"[^>]*><f>A2\*2<\/f><v>6<\/v>/u);
  });
});
