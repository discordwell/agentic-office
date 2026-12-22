// A new document's page line, [A4 portrait · margins 57 pt] ⟦end of the document⟧, goes in with its text in one save:
// also where a table beside it is held back, and its tables are as wide as the new page's text.
import { rmSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const ROWS = ["| Hive | Frames |", "| Alder | 10 |", "| Birch | 8 |"];
const A4 = '<w:pgSz w:w="11906" w:h="16838"/>';
/** A4's width less two margins of 57 pt, in twentieths of a point. */
const TEXT = 11906 - 2 * 57 * 20;

async function hives(lines: readonly string[]) {
  const file = written("Hives.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    `${(ls[0] ?? "").trim()} The hives in spring.`,
    ...lines,
    "[A4 portrait · margins 57 pt] ⟦end of the document⟧",
  ]);
  return { file, out: await runAo(["save", file], {}) };
}

const wide = (file: string): number =>
  [...mainXml(file).matchAll(/<w:gridCol w:w="(\d+)"\/>/gu)].reduce((n, m) => n + Number(m[1]), 0);

it("sets the page of a new document in the save that writes its text and its table", async () => {
  const { file, out } = await hives(["All five came through.", ...ROWS, "Fed in March."]);
  expect(out.exit, out.text).toBe(0);
  expect(mainXml(file)).toContain(A4);
  expect(Math.abs(wide(file) - TEXT)).toBeLessThan(10);
});

it("sets it where the table is held back, which then goes in as wide as the new page's text", async () => {
  const { file, out } = await hives(["All five came through.", "[widths 0 pt, 90 pt] ⟦table⟧", ...ROWS]);
  expect(out.text).toContain("a column 0 pt wide");
  expect(out.text).not.toMatch(/keepWidths|Letter portrait/u);
  expect(mainXml(file)).toContain(A4);
  editBody(file, (ls) => ls.filter((l) => !l.startsWith("[widths 0 pt")));
  const again = await runAo(["save", file], {});
  expect(again.exit, again.text).toBe(0);
  expect(bodyLines(file).join("\n")).toContain("Birch");
  expect(Math.abs(wide(file) - TEXT)).toBeLessThan(10);
});
