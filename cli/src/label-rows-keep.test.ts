// A table whose rows all have exact heights, as a sheet of labels has, takes no keep of the engine's: a page breaks
// between any two of its rows, as the sheet's labels are cut, so no sheet is left with an empty label's room. A row
// added to such a sheet keeps no row with the next, and a new one keeps none, kept whole only where its rows' heights
// fit on one page.
import { rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const END = "[A4 portrait · margins 14 pt] ⟦end of the document⟧";
const label = (n: number, holds: string): string => `| [Title] KEG ${n} ¶ **holds** ${holds} |`;
const HOLDS = ["wicks", "hinges", "tallow", "twine", "lamp oil"];

/** Each row of the file's first table: how many of its paragraphs keep with the next. */
const keeps = (file: string): number[] => {
  const table = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(mainXml(file))?.[0] ?? "";
  return [...table.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map(
    (m) => m[0].split("<w:keepNext/>").length - 1,
  );
};

async function made(lines: readonly string[]): Promise<{ file: string; text: string }> {
  const file = written("Wexcombe store.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, () => [...lines, END]);
  const out = await runAo(["save", file], {});
  expect(out.text).not.toMatch(/Not saved|Not written/u);
  return { file, text: out.text };
}

describe("a sheet of labels, rows of exact height", () => {
  it("keeps no row with the next when a label is added to it", async () => {
    const sheet = HOLDS.slice(0, 4).map((h, k) => label(k + 1, h));
    const { file } = await made(["[no lines · widths 500 pt · rows 138 mm] ⟦table⟧", ...sheet]);
    editBody(file, (ls) => {
      const at = ls.findLastIndex((l) => l.includes("KEG 4"));
      const added = `[height 138 mm] ${label(5, "lamp oil")}`;
      return [...ls.slice(0, at + 1), added, ...ls.slice(at + 1)];
    });
    const out = await runAo(["save", file], {});
    expect(out.exit).toBe(0);
    expect(out.text).not.toMatch(/last two rows together/u);
    expect(keeps(file)).toEqual([0, 0, 0, 0, 0]);
    expect(bodyLines(file)[0]).not.toMatch(/last rows kept|kept on one page/u);
  });

  it("new, of plain words, keeps no row with the next, though five fit no page", async () => {
    const rows = HOLDS.map((h, k) => `| KEG ${k + 1} ${h} |`);
    const line = "[no lines · no header row · widths 500 pt · rows 138 mm] ⟦table⟧";
    const { file } = await made([line, ...rows]);
    expect(keeps(file)).toEqual([0, 0, 0, 0, 0]);
    expect(bodyLines(file)[0]).not.toMatch(/last rows kept|kept on one page/u);
  });
});
