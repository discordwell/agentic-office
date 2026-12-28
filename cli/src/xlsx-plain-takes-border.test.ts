// `plain` on cells takes their border and their indent off with the rest of their look: a new `B2: plain` under a
// range's line, whether that line gave the cells their border in an earlier save or gives it in the same one. The save
// said the line was written and the cell kept its border.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A new workbook with nine skiffs' numbers in A1:C3, saved with these lines in format.md. */
async function drawn(...looks: readonly string[]): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Skiffs.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "1 | 4 | 7 | 2\n2 | 5 | 8 | 3\n3 | 6 | 9 | 1\n");
  expect(await looked(file, ...looks)).not.toMatch(/Not written/u);
  return file;
}

/** The receipt of a save with these lines added to format.md. */
async function looked(file: string, ...lines: readonly string[]): Promise<string> {
  const format = join(`${file}.ao`, "format.md");
  const text = readFileSync(format, "utf8").trimEnd();
  const head = text.includes("## Sheet1") ? "" : "## Sheet1\n";
  writeFileSync(format, `${text}\n${head}${lines.join("\n")}\n`);
  return (await runAo(["save", file], NO_RENDERER)).text;
}

/** The cells of A1:C3 with a border, and those with an indent. */
function shown(file: string): { readonly border: string; readonly indent: string } {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const { sheets, styles } = m.model;
  const cells = [1, 2, 3].flatMap((r) => sheets[0]?.cells.row(r) ?? []);
  const those = (has: (c: ReturnType<typeof styles.classOf>) => boolean): string =>
    cells
      .filter((c) => has(styles.classOf(c.xf)))
      .map((c) => `${String.fromCharCode(64 + c.at.col)}${c.at.row}`)
      .join(" ");
  return {
    border: those((c) => c?.border === true),
    indent: those((c) => (c?.align.indent ?? 0) > 0),
  };
}

const ALL_BUT_B2 = "A1 B1 C1 A2 C2 A3 B3 C3";

it("takes off a border an earlier save drew", async () => {
  const file = await drawn("A1:C3: border");
  const text = await looked(file, "B2: plain");
  expect(shown(file).border).toBe(ALL_BUT_B2);
  expect(text).not.toMatch(/Not written/u);
  expect(readFileSync(join(`${file}.ao`, "format.md"), "utf8")).not.toMatch(/A1:C3/u);
});

it("takes off a border and an indent the line above it gives in the same save", async () => {
  const file = await drawn("A1:C3: border · indent 2", "B2: plain");
  expect(shown(file)).toEqual({ border: ALL_BUT_B2, indent: ALL_BUT_B2 });
});

it("keeps the border its own line states", async () => {
  const file = await drawn("A1:C3: bold · border");
  await looked(file, "B2: plain · border");
  expect(shown(file).border).toBe("A1 B1 C1 A2 B2 C2 A3 B3 C3");
});

it("takes off a size with the rest", async () => {
  const file = await drawn("A1:C3: size 15 · bold", "A1: size 11");
  expect(await looked(file, "B2: plain")).not.toMatch(/Not written/u);
  const format = readFileSync(join(`${file}.ao`, "format.md"), "utf8").split("\n").filter((l) => /^[A-C]\d/u.test(l));
  expect(format).toEqual(["A1: bold", "B1:C1: bold · size 15", "A2: bold · size 15", "C2: bold · size 15", "A3:C3: bold · size 15"]);
});
