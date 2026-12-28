// A sheet with a conditional format a cell, alike but for the numbers they test, shows them as one line in its file
// and one in format.md, as other long lists are shortened. Left alone the line leaves the rules as they are; removed,
// it removes them, but for those written on lines of their own in its place; changed, it is refused with what to
// write. A rule of another pattern, and a dozen of one, keep a line each.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A sheet of `rows` crocks: each cell of column B has a rule of its own number, and column A one of its own. */
function larder(rows: number): string {
  const s = new XSheet("Larder");
  s.line(1, 1, [{ v: "Crock" }, { v: "Held" }]);
  for (let r = 2; r <= rows + 1; r++) {
    s.line(r, 1, [{ v: `Cruet ${r - 1}` }, { v: r }]);
    s.conditional.push({ sqref: `B${r}`, formula: `B${r}>${r * 3}`, dxf: "good" });
  }
  s.conditional.push({ sqref: `A2:A${rows + 1}`, formula: 'A2="Ladle"', dxf: "good" });
  return bookFile("Larder.xlsx", [s]);
}

const read = (file: string, path: string): string => readFileSync(join(`${file}.ao`, path), "utf8");
const linesOf = (text: string, start: RegExp): string[] => text.split("\n").filter((l) => start.test(l));

/** How many conditional formats the file holds. */
function rulesIn(file: string): number {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m.model.sheets[0]?.conditional.length ?? 0;
}

/** The book of 40 rules and one, its format.md line of many rewritten by `change` and saved. */
async function saved(change: (line: string) => string): Promise<{ exit: number; receipt: string; rules: number }> {
  const file = larder(40);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "format.md");
  const was = readFileSync(path, "utf8");
  const now = was.replace(/^conditional B2:B41, .*\n/mu, change);
  expect(now).not.toBe(was);
  writeFileSync(path, now);
  const r = await runAo(["save", file], NO_RENDERER);
  return { exit: r.exit, receipt: r.text, rules: rulesIn(file) };
}

it("shows rules of one pattern on one line of the sheet's file and one of format.md", async () => {
  const file = larder(40);
  await runAo(["open", file], NO_RENDERER);
  const facts = linesOf(read(file, "sheets/Larder.md"), /^# conditional format/u);
  expect(facts).toHaveLength(2);
  expect(facts[0]).toMatch(
    /^# conditional formats on B2:B41, 40 rules of one pattern: .*when B2>6 on B2, .*when B3>9 on B3 … .*when B41>123 on B41$/u,
  );
  const rules = linesOf(read(file, "format.md"), /^conditional /u);
  expect(rules).toHaveLength(2);
  expect(rules[0]).toMatch(/^conditional B2:B41, 40 rules of one pattern: /u);
  expect(rules[1]).toMatch(/^conditional A2:A41: .*when A2="Ladle"$/u);
});

it("leaves them as they are in a save that leaves their line", async () => {
  const file = larder(40);
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Larder.md");
  writeFileSync(path, readFileSync(path, "utf8").replace("Cruet 3 | 4", "Cruet 3 | 5"));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  expect(r.text).not.toContain("rule");
  expect(rulesIn(file)).toBe(41);
});

it("removes them with their line, and says so once", async () => {
  const { exit, receipt, rules } = await saved(() => "");
  expect(exit).toBe(0);
  expect(rules).toBe(1);
  expect(receipt).toMatch(/^- format\.md line \d+: 40 rules removed$/mu);
  expect(receipt).toContain("- 40 rules are removed, of Larder!B2:B41");
  expect(receipt.split("\n").length).toBeLessThan(12);
});

it("keeps those written on lines of their own in its place", async () => {
  const own = (line: string): string => {
    const [, first, second] = /pattern: (.*?) on B2, (.*?) on B3 … /u.exec(line) ?? [];
    return `conditional B2: ${first}\nconditional B3:B9: ${second}\n`;
  };
  const { exit, receipt, rules } = await saved(own);
  expect(exit, receipt).toBe(0);
  expect(rules).toBe(3);
  expect(receipt).toContain("38 rules are removed, of Larder!B4:B41");
  expect(receipt).toContain("the conditional format of Larder!B3 now covers Larder!B3:B9");
});

it("refuses a change of the line and keeps the rules", async () => {
  const { exit, receipt, rules } = await saved((l) => l.replace("B2:B41", "B2:B60"));
  expect(exit).toBe(1);
  expect(rules).toBe(41);
  expect(receipt).toContain("it stands for 40 rules, and no change of it is written: write it back as `conditional B2:B41, 40 rules");
});

it("shows a dozen rules of one pattern a line each", async () => {
  const file = larder(12);
  await runAo(["open", file], NO_RENDERER);
  expect(linesOf(read(file, "format.md"), /^conditional /u)).toHaveLength(13);
  expect(linesOf(read(file, "sheets/Larder.md"), /^# conditional format on/u)).toHaveLength(13);
});
