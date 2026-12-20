// What a partly refused save says of the folder's files: a file named "Kept as you wrote them" holds only the lines the
// agent wrote; a file laid out anew but for the lines not written is said to be so, never "as you wrote them".
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const WICKS: readonly [string, number, number][] = [
  ["Drisk", 7, 2],
  ["Moxen", 6, 3],
  ["Tavel", 5, 4],
  ["Quorle", 4, 4],
];

/** Four wicks with Ratio and Score filled by column formulas, saved; the path of their sheet's file. */
async function wickery(): Promise<{ file: string; sheet: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Wickery.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  const rows = WICKS.flatMap(([name, lit, dark], k) => {
    const r = k + 2;
    return [`A${r}: ${name}`, `B${r}: ${lit}`, `C${r}: ${dark}`, `D${r}: =B${r}/C${r}`, `E${r}: =B${r}*3+C${r}`];
  });
  const lines = ["A1: Wick", "B1: Lit", "C1: Dark", "D1: Ratio", "E1: Score", ...rows, "A8: =SUM(B2:B5)"];
  writeFileSync(sheet, `# Sheet1\n${lines.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  expect(readFileSync(sheet, "utf8")).toMatch(/^D2:D5: =B2\/C2$/mu);
  return { file, sheet };
}

/** The files the receipt says it kept as written, each of whose lines is not one the agent wrote. */
function unwritten(receipt: string, folder: string, wrote: ReadonlyMap<string, string>): string[] {
  const named = /^Kept as you wrote them, to fix: (.*)\.$/mu.exec(receipt)?.[1]?.split(", ") ?? [];
  return named.flatMap((path) => {
    const mine = new Set((wrote.get(path) ?? "").split("\n"));
    const now = readFileSync(join(folder, path), "utf8").replace(/\n$/u, "").split("\n");
    return now.filter((l) => !mine.has(l)).map((l) => `${path}: ${l}`);
  });
}

it("says a file laid out anew but for its line not written is so, not kept as written", async () => {
  const { file, sheet } = await wickery();
  const lines = readFileSync(sheet, "utf8")
    .split("\n")
    .filter((l) => !/^[DE]2:[DE]5: /u.test(l))
    .map((l) => {
      const m = /^(\d) \| (.*)$/u.exec(l);
      if (m === null || m[1] === "1") return l.replace(/^A8: .*$/u, "A8: =SUM(B2:B5");
      const [r, cells] = [m[1], (m[2] ?? "").split(" | ")];
      if (r === "3") cells[2] = "1";
      cells[3] = `=B${r}/C${r}`;
      cells[4] = `=B${r}*3+C${r}`;
      return `${r} | ${cells.join(" | ")}`;
    });
  writeFileSync(sheet, lines.join("\n"));
  const wrote = new Map([["sheets/Sheet1.md", lines.join("\n")]]);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).toMatch(/^Not written, to fix:$/mu);
  expect(unwritten(saved.text, `${file}.ao`, wrote)).toEqual([]);
  expect(saved.text).toContain(
    "The lines not written are kept as you wrote them, to fix, and the rest laid out anew from the saved file, so read before you edit them again: sheets/Sheet1.md.",
  );
  expect(readFileSync(sheet, "utf8")).toMatch(/^A8: =SUM\(B2:B5$/mu);
});

it("says a file kept whole, as a save that writes nothing, is kept as written", async () => {
  const { file, sheet } = await wickery();
  const text = readFileSync(sheet, "utf8").replace(/^A8: .*$/mu, "A8: =SUM(B2:B5");
  writeFileSync(sheet, text);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).toMatch(/^Kept as you wrote them, to fix: sheets\/Sheet1\.md\.$/mu);
  expect(unwritten(saved.text, `${file}.ao`, new Map([["sheets/Sheet1.md", text]]))).toEqual([]);
});
