// A drop-down list that reads its choices from cells shows each choice as its cell holds it: text with an arrow in it
// whole, and a formula by the value it shows.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("lists a choice that holds an arrow whole, and a formula's choice by its value", async () => {
  const s = new XSheet("Dovetails");
  s.line(1, 1, [{ v: "step" }, { v: "bench" }, { v: "now at" }]);
  s.line(2, 1, [{ v: "cut → sand" }, { v: 7 }, { v: "oiled" }]);
  s.line(3, 1, [{ v: "sand → oil" }]);
  s.line(4, 1, [{ v: "oiled" }]);
  s.line(5, 1, [{ f: '"bench "&B2', v: "bench 7" }]);
  s.line(6, 1, [{ f: '"in → out"', v: "in → out" }]);
  const file = bookFile("Dovetails.xlsx", [s]);
  await runAo(["open", file], NO_RENDERER);
  const format = join(`${file}.ao`, "format.md");
  writeFileSync(
    format,
    `${readFileSync(format, "utf8").trimEnd()}\nvalidation C2:C9: takes one of: (from A2:A6)\n`,
  );
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).toContain("a new drop-down list covers Dovetails!C2:C9");
  const choices = "takes one of: cut → sand, sand → oil, oiled, bench 7, in → out (from $A$2:$A$6)";
  const sheet = readFileSync(join(`${file}.ao`, "sheets", "Dovetails.md"), "utf8");
  expect(sheet.split("\n").filter((l) => l.includes("takes one of"))).toEqual([`# C2:C9 ${choices}`]);
  const rules = readFileSync(format, "utf8");
  expect(rules.split("\n").filter((l) => l.startsWith("validation "))).toEqual([
    `validation C2:C9: ${choices}`,
  ]);
});
