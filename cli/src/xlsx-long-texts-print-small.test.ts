// A sheet one page wide that prints small because long texts stand in many of its rows, or because a column is very
// wide, is said with the way out: the cells to wrap and the widths to set in format.md. Those lines written as the save
// gives them, the sheet prints at the scale it named. The save named the text and the scale alone.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { printEstimate } from "@agentic-office/service/core/printing";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "./xlsx/layout.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const NOTE =
  "The pollards by the old gate were cut twice this winter, once before the flood and once after it, so the second cut was thin and half of it went for wattle.";
const NUMBERS = Array.from({ length: 12 }, (_, k) => k + 2);
const REMARKS = ["1 | Pollard | Hurdles | Wattle", ...NUMBERS.map((r) => `${r} | Tuft ${r} | ${r * 3} | ${r}. ${NOTE} ${NOTE}`)];
const TWO = ["1 | Pollard | Wattle | Hurdles | Withy", ...NUMBERS.map((r) => `${r} | Tuft ${r} | ${r}. ${NOTE} | ${r} | ${r}. ${NOTE}`)];

interface Save {
  readonly file: string;
  /** The receipt's line on how the sheet prints. */
  readonly line: string;
}

async function saved(file: string): Promise<Save> {
  const { text } = await runAo(["save", file], NO_RENDERER);
  expect(text).not.toMatch(/Not written/u);
  return { file, line: text.split("\n").find((l) => l.startsWith("- Sheet1 prints about")) ?? "" };
}

/** Adds lines for Sheet1 to format.md; a widths line takes the place of the one there. */
function look(file: string, lines: readonly string[]): void {
  const path = join(`${file}.ao`, "format.md");
  const widths = lines.some((l) => l.startsWith("widths:"));
  const kept = readFileSync(path, "utf8").trimEnd().split("\n").filter((l) => !(widths && l.startsWith("widths:")));
  const head = kept.includes("## Sheet1") ? [] : ["## Sheet1"];
  writeFileSync(path, `${[...kept, ...head, ...lines].join("\n")}\n`);
}

async function made(rows: readonly string[], looks: readonly string[] = []): Promise<Save> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Pollards.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `${rows.join("\n")}\n`);
  if (looks.length > 0) look(file, looks);
  return saved(file);
}

/** The percent the saved file's only sheet prints at. */
function scaleOf(file: string): number {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const sheet = m.model.sheets[0];
  if (sheet === undefined) throw new Error("no sheet");
  return printEstimate(m.model, sheet).scale;
}

/** The lines of format.md the receipt's line gives, and the percent it says the sheet then prints at. */
function advice(line: string): { readonly lines: string[]; readonly scale: number } {
  const wraps = [...line.matchAll(/`([A-Z]+\d+:[A-Z]+\d+: wrap)`/gu)].map((m) => m[1] ?? "");
  const widths = /(?:and|[;:]) ((?:[A-Z]+ \d+(?: · )?)+) on (?:the|format\.md's) widths line/u.exec(line)?.[1];
  const scale = Number(/so the sheet prints one page across at about (\d+)%/u.exec(line)?.[1]);
  return { lines: [...wraps, ...(widths === undefined ? [] : [`widths: ${widths}`])], scale };
}

describe("a sheet that prints small because of its long texts", () => {
  it.each([
    ["a remark in every row of the last column", REMARKS, [], ["C2:C13: wrap"]],
    ["remarks in two columns set 120 wide", TWO, ["widths: A 10 · B 120 · C 8 · D 120"], ["B2:B13: wrap", "D2:D13: wrap"]],
    ["notes under one another, nothing beside them", REMARKS.map((l) => `A${l.replace(/ \|.*\| /u, ": ")}`), [], ["A2:A13: wrap"]],
  ])("is said with the cells to wrap and their widths: %s", async (_, rows, looks, wraps) => {
    const { file, line } = await made(rows, looks);
    expect(scaleOf(file)).toBeLessThan(60);
    const { lines, scale } = advice(line);
    expect(lines.slice(0, -1), line).toEqual(wraps);
    expect(scale).toBeGreaterThanOrEqual(90);
    look(file, lines);
    await saved(file);
    expect(scaleOf(file)).toBe(scale);
  });

  it("is said with the width alone where the column is wide and its texts are short or wrapped", async () => {
    const { file, line } = await made(["1 | Pollard | Wattle", "2 | Fore | cut", "3 | Aft | left"], ["widths: B 220"]);
    expect(line).toMatch(/; column B is 220 wide; /u);
    const { lines, scale } = advice(line);
    expect(lines).toHaveLength(1);
    look(file, lines);
    await saved(file);
    expect(scaleOf(file)).toBe(scale);
    expect(scale).toBe(100);
  });
});
