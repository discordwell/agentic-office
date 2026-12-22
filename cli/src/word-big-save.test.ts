// A save of a Word file takes time with the number of its changes and never with their square: four times the lines
// changed, tracked or not, make it search its lists of changes, lines and marks about four times as much.
import { existsSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { itemsSearched } from "./testing/list-searches.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const line = (k: number): string =>
  `<w:p><w:r><w:t>Vat ${k} holds the brine drawn at dawn, and the salt of pan ${k} is raked by noon.</w:t></w:r></w:p>`;

/** The items a save of `count` paragraphs searches, two words changed in each. */
async function searched(count: number, track: readonly string[]): Promise<number> {
  const file = wordFile(`saltworks ${count}.docx`, Array.from({ length: count }, (_, k) => line(k + 1)).join(""));
  expect((await ao("open", file, ...track)).exit).toBe(0);
  const [whole, parts] = [join(`${file}.ao`, "body.md"), join(`${file}.ao`, "body")];
  for (const path of existsSync(whole) ? [whole] : readdirSync(parts).map((name) => join(parts, name)))
    writeFileSync(path, readFileSync(path, "utf8").replace(/\bdawn\b/gu, "dusk").replace(/\braked\b/gu, "drawn off"));
  let saved = "";
  const n = await itemsSearched(async () => {
    saved = (await ao("save", file)).text;
  });
  expect(saved).toContain(`Saved saltworks ${count}.docx: ${count} changes`);
  return n;
}

it.each([["tracked", ["--track"]], ["made directly", []]] as const)(
  "searches its lists about four times as much for four times the lines changed, %s",
  { timeout: 300_000 },
  async (_, track) => {
    const [few, many] = [await searched(60, track), await searched(240, track)];
    expect(many).toBeLessThan(7 * few);
  },
);
