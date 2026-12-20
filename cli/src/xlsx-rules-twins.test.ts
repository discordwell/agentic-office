// A sheet often holds several conditional rules of one look on ranges that grew apart. Their lines in format.md read
// the same but for the range, so a line whose range no rule has is one of them moved: the rule whose own line is gone
// takes that range, and only the rules left without any line are removed. A line more than the rules there are grows
// the first of them. Each result is read from the folder laid out anew from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile, shortColumn } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const TWINS = ["C2:C11", "C3:C12", "C4:C13", "C5:C14"];

/** A sheet of items with its highlight rule and three more of the same look on ranges of their own, opened. */
async function opened(): Promise<string> {
  const sheet = shortColumn(20, 10);
  for (const sqref of TWINS.slice(1)) sheet.conditional.push({ sqref, formula: "C2>100", dxf: "good" });
  const file = bookFile("Items.xlsx", [sheet]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return file;
}

const formatPath = (file: string): string => join(`${file}.ao`, "format.md");
/** The ranges of format.md's conditional lines, in order. */
const ruleRanges = (file: string): string[] =>
  [...readFileSync(formatPath(file), "utf8").matchAll(/^conditional ([^:]+(?::[A-Z]+\d+)?(?: [A-Z]+\d+:[A-Z]+\d+)*): /gmu)].map(
    (m) => m[1] ?? "",
  );

/** format.md's conditional lines rewritten by `change` (each line's range in, the ranges to keep out), then saved. */
async function saved(
  file: string,
  change: (ranges: readonly string[]) => readonly string[],
): Promise<{ exit: number; text: string }> {
  const lines = readFileSync(formatPath(file), "utf8").split("\n");
  const first = lines.findIndex((l) => l.startsWith("conditional "));
  const words = (lines[first] ?? "").replace(/^conditional [^:]+:[A-Z]+\d+: /u, "");
  const rest = lines.filter((l) => !l.startsWith("conditional "));
  const now = change(TWINS).map((r) => `conditional ${r}: ${words}`);
  writeFileSync(formatPath(file), [...rest.slice(0, first), ...now, ...rest.slice(first)].join("\n"));
  return runAo(["save", file], NO_RENDERER);
}

describe("conditional rules of one look", () => {
  it("show a line each", async () => {
    expect(ruleRanges(await opened())).toEqual(TWINS);
  });

  it("leave one rule on the range its line names when that line is changed and the others' lines are removed", async () => {
    const file = await opened();
    const s = await saved(file, () => ["C2:C21"]);
    expect(s.exit).toBe(0);
    expect(ruleRanges(file)).toEqual(["C2:C21"]);
    expect(s.text).toMatch(/the conditional format of Items!C2:C11 now covers Items!C2:C21/u);
  });

  it("keep each rule whose own line stays and remove one whose line is removed", async () => {
    const file = await opened();
    expect((await saved(file, (r) => r.filter((x) => x !== "C3:C12"))).exit).toBe(0);
    expect(ruleRanges(file)).toEqual(["C2:C11", "C4:C13", "C5:C14"]);
  });

  it("grow the first of them by a line more than the rules there are", async () => {
    const file = await opened();
    const s = await saved(file, (r) => [...r, "C16:C18"]);
    expect(s.exit).toBe(0);
    expect(ruleRanges(file)).toEqual(["C2:C11 C16:C18", "C3:C12", "C4:C13", "C5:C14"]);
  });
});
