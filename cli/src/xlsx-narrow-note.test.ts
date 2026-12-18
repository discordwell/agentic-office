// The head of a workbook's sheet file names each column too narrow in print with the width it has and the width that
// shows its cells whole, which is the greater: a text wider than the widest column a save makes is counted in full.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const SIGHTING =
  "The red kite drifts above the barley field each evening, circling twice over the lane before it settles in the tall ash tree beside the brook.";

/** Sheet "Field": a sighting's long words in B1 between two short cells, B given `width` characters; its head line. */
async function narrowLine(width: number): Promise<string | undefined> {
  const file = bookFile("Birds.xlsx", [new XSheet("Field")]);
  await runAo(["open", file], NO_RENDERER);
  const add = (path: string, lines: readonly string[]): void => {
    const at = join(`${file}.ao`, path);
    writeFileSync(at, `${readFileSync(at, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
  };
  add("sheets/Field.md", ["A1: F2", `B1: ${SIGHTING}`, "C1: N"]);
  add("format.md", [`widths: A 5 · B ${width} · C 8`]);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  return readFileSync(join(`${file}.ao`, "sheets/Field.md"), "utf8")
    .split("\n")
    .find((l) => l.startsWith("# too narrow in print:"));
}

describe("a column too narrow in print", () => {
  it.each([30, 72])("at width %i is named with a need greater than its width", async (width) => {
    const line = await narrowLine(width);
    const m = /B 1 texts cut off by the next cell \(width (\d+(?:\.\d+)?), needs (\d+)\)/u.exec(
      line ?? "",
    );
    expect(m?.[1]).toBe(String(width));
    expect(Number(m?.[2])).toBeGreaterThan(width);
  });
});
