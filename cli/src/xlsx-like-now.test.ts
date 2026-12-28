// A line `B2: like A2` of format.md gives B2 the look A2 has once the save is made, the one another line of the same save
// gives A2 among it, wherever that line stands.
import { appendFileSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A new workbook of coble parts saved, then again with these lines in format.md. */
async function looked(...lines: readonly string[]) {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Cobles.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "1 | Coble | Weight\n2 | Thwart | 46113\n3 | Keelson | 2\n");
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  appendFileSync(join(`${file}.ao`, "format.md"), `\n## Sheet1\n${lines.join("\n")}\n`);
  return { file, ...(await runAo(["save", file], NO_RENDERER)) };
}
function modelIn(file: string) {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  return m.model;
}
/** What the file holds of B2's look. */
function lookOf(file: string): Record<string, unknown> {
  const m = modelIn(file);
  const c = m.sheets[0]?.cells.get(2, 2);
  const look = c === undefined ? undefined : m.styles.classOf(c.xf);
  if (look === undefined) throw new Error("B2 has no look");
  const { font, align, fill, numberFormat } = look;
  return { bold: font.bold, italic: font.italic, size: font.size, face: font.name, color: font.color, fill, across: align.horizontal, number: numberFormat.code };
}

it("a range like a cell takes the look its line gives that cell in the same save, as do those like the range", async () => {
  const { file, exit, text } = await looked("C1: like B2 · italic", "B2: like A2", "A2: bold · fill DDEBF7");
  expect(exit, text).toBe(0);
  expect(lookOf(file)).toMatchObject({ bold: true, fill: "DDEBF7", italic: false });
  expect(readFileSync(join(`${file}.ao`, "format.md"), "utf8")).toMatch(/^C1: bold · italic · fill DDEBF7/mu);
});

it("a look beside the like goes over it", async () => {
  const { file, exit, text } = await looked("A2: bold · size 9", "B2: like A2 · size 14");
  expect(exit, text).toBe(0);
  expect(lookOf(file)).toMatchObject({ bold: true, size: 14 });
});
