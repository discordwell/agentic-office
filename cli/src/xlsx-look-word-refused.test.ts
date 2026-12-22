// A look line's word no save takes is refused with what to write: an indent that is no whole number of steps by the form
// of one, a number format by a test by the line its rule goes on, and a word that is none by every word a line takes. The list
// left out indent, size, border and the rest, so `indent 2.5` read as if no indent could be set.
import { appendFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The receipt of a new workbook saved with `A2: <word>` in format.md. */
async function refusal(word: string): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Creels.xlsx");
  await runAo(["new", file], NO_RENDERER);
  writeFileSync(join(`${file}.ao`, "sheets/Sheet1.md"), "A1: Creel\nA2: Withy\n");
  appendFileSync(join(`${file}.ao`, "format.md"), `\n## Sheet1\nA2: ${word}\n`);
  return (await runAo(["save", file], NO_RENDERER)).text;
}

it.each(["indent 2.5", "indent"])("refuses `%s` with the form of an indent", async (word) => {
  const says = `"${word}" is no indent Excel takes: an indent is a whole number of steps, as \`indent 2\``;
  expect(await refusal(word)).toContain(says);
});

it.each(["number 0.0 when B2>1"])("refuses `%s` with the line a rule goes on", async (word) => {
  const says = `"${word}" is a look by a test, which is a rule on a line of its own, with the cells it is for: write it as \`conditional B2:B9: ${word}\``;
  expect(await refusal(word)).toContain(says);
});

it.each(["fill FFEE00 when B2>4", "red when B2>4"])("writes `%s`, all its line says of its cells, as their rule", async (word) => {
  expect(await refusal(word)).toContain(`conditional A2: ${word}`);
});

it("takes the word when in a number format's own quotes", async () => {
  expect(await refusal('number 0 "days when dry"')).toMatch(/^Saved/u);
});

it("lists every word a look line takes where it refuses one", async () => {
  const text = await refusal("sparkling");
  const list = /"sparkling" is no word of a look: ([^\n]*)\.$/mu.exec(text)?.[1]?.split(", ") ?? [];
  expect(list).toEqual(
    expect.arrayContaining(["bold", "wrap", "size", "indent", "border", "underlined", "struck through", "font"]),
  );
});
