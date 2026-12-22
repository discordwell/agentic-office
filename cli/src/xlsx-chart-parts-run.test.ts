// A chart's line of charts.md typed with no ` · ` between its cells, its place and its legend, `of B2:B5 by A2:A5 at
// D2:K16`, is the chart it says, where it was refused as no part of a chart line.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

async function chart(words: string) {
  const file = join(dirname(written("Creels.txt", new Uint8Array())), "Creels.xlsx");
  await runAo(["new", file], {});
  const at = (name: string): string => join(`${file}.ao`, name);
  const rows = ["| Weed | Creels |", "| Kelp | 4 |", "| Laver | 5 |", "| Tangle | 6 |", "| Wrack | 7 |"];
  writeFileSync(at("sheets/Sheet1.md"), `${readFileSync(at("sheets/Sheet1.md"), "utf8")}\n${rows.join("\n")}\n`);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  writeFileSync(at("charts.md"), `${readFileSync(at("charts.md"), "utf8").trimEnd()}\n\n## Sheet1\n\nchart: column "Creels by weed" ${words}\n`);
  const out = await runAo(["save", file], {});
  return { ...out, line: readFileSync(at("charts.md"), "utf8").split("\n").find((l) => l.startsWith("chart 1:")) ?? "" };
}

it.each([
  "of B2:B5 by A2:A5 at D2:K16 legend none",
  "of B2:B5 by A2:A5 · at D2:K16 legend none",
  "at D2:K16 series B2:B5 · categories A2:A5 legend none",
])("`%s` is each of its parts", async (words) => {
  const { exit, text, line } = await chart(words);
  expect(exit, text).toBe(0);
  expect(line).toMatch(/\bat D2:K16\b/u);
  expect(line).toMatch(/categories (?:Sheet1!)?A2:A5/u);
  expect(line).toMatch(/series (?:Sheet1!)?B2:B5/u);
  expect(line).not.toContain("legend bottom");
});

it("a word that is no part of a chart's line refuses it as before", async () => {
  const { exit, text } = await chart("of B2:B5 by A2:A5 at D2:K16 sparkly");
  expect(exit).toBe(1);
  expect(text).toContain("is no part of a chart line");
});
