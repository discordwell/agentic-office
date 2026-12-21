// Numbers and dates that show ### in a column the save made or found too narrow are named by their cells, with the
// width that shows them, and never told to wrap, which Excel does to text alone. The receipt counted them, "3 more cells
// show ###: widen it in format.md, or wrap the text", and said neither which nor how wide.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The save of a new workbook of neaps' days in B2:B4, column B `width` wide: the file and the receipt. */
async function neaps(width: number): Promise<{ readonly file: string; readonly text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Neaps.xlsx");
  await runAo(["new", file], NO_RENDERER);
  const days = ["2031-03-05", "2031-09-17", "2031-06-02"];
  const rows = days.map((d, k) => `${k + 2} | Neap ${k + 1} | ${d}`);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), `1 | Neap | Day\n${rows.join("\n")}\n`);
  const format = join(`${file}.ao`, "format.md");
  const looks = `## Sheet1\nB2:B4: number dddd d mmmm yyyy\nwidths: A 12 · B ${width}`;
  writeFileSync(format, `${readFileSync(format, "utf8").trimEnd()}\n${looks}\n`);
  return { file, text: (await runAo(["save", file], NO_RENDERER)).text };
}

it("names the cells and a width that shows them, which the widths line then sets", async () => {
  const { file, text } = await neaps(13);
  const line = /^- Sheet1 column B: B2, B3, B4 show ###.* width (\d+) shows them \(it is 13\): set B \1 on/mu.exec(text);
  expect(line, text).not.toBeNull();
  expect(text).not.toMatch(/more cells show ###|or wrap the text/u);

  const format = join(`${file}.ao`, "format.md");
  const wider = readFileSync(format, "utf8").replace("B 13", `B ${line?.[1] ?? ""}`);
  writeFileSync(format, wider);
  expect((await runAo(["save", file], NO_RENDERER)).text).not.toMatch(/###/u);
  expect(readFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "utf8")).not.toMatch(/###/u);
});

it("says nothing of a column wide enough", async () => {
  expect((await neaps(30)).text).not.toMatch(/###/u);
});
