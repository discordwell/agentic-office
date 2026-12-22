// A new workbook's format.md lists the words of a look a save sets as written, a size and an indent among them, so that
// a title is given a size of its own in the first save: they stood three lines down, among the words that are copied.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

it("lists size and indent with the other words of a look, and a save sets each as written", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Quay.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const format = join(`${file}.ao`, "format.md");
  const head = readFileSync(format, "utf8");
  const list = (head.split("\n").find((l) => l.startsWith("# number ")) ?? "").split(" · ");
  expect(list).toEqual(expect.arrayContaining(["size 16", "bold", "indent 1", "wrap"]));
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "A1: Quay dues\nA3: Berth\nB3: Dues\nA4: North\nB4: 41\n");
  writeFileSync(format, `${head.trimEnd()}\nA1: size 16 · bold\nA4: indent 1\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).not.toContain("Not written");
  const shown = readFileSync(format, "utf8");
  expect(shown).toMatch(/^A1: bold · size 16$/mu);
  expect(shown).toMatch(/^A4: align left · indent 1$/mu);
});
