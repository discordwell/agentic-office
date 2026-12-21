// A turn written on a page line in other words than page-order.md's own is taken, on the file's own page and on one
// brought in; anything else a page line asks for is refused by its line with what a page line does, and the list stays
// as it was written, so no edit is dropped without a word.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const comfrey = textPdf(["one", "two", "three"].map((n) => ({ lines: [`Comfrey bed ${n}`] })));
const ragstone = textPdf([{ lines: ["Ragstone wall"] }]);

/** The file opened, each page line given to `edit`, and the save's answer. */
async function saved(edit: (lines: string[]) => string[]): Promise<{ file: string; exit: number; text: string }> {
  const file = besides({ "comfrey.pdf": comfrey, "ragstone.pdf": ragstone })["comfrey.pdf"] ?? "";
  await runAo(["open", file], {});
  const order = join(`${file}.ao`, "page-order.md");
  writeFileSync(order, `${edit(folderLines(file, "page-order.md").filter((l) => l.startsWith("{"))).join("\n")}\n`);
  return { file, ...(await runAo(["save", file], {})) };
}
/** Each page's /Rotate, in the order of its page tree. */
function rotations(file: string): number[] {
  const text = readFileSync(file).toString("latin1");
  const kids = /\/Kids\s*\[([^\]]*)\]/u.exec(text)?.[1] ?? "";
  return [...kids.matchAll(/(\d+) 0 R/gu)].map(([, n]) =>
    Number(/\/Rotate (\d+)/u.exec(new RegExp(`(?:^|\\n)${n} 0 obj([\\s\\S]*?)endobj`, "u").exec(text)?.[1] ?? "")?.[1] ?? 0),
  );
}

it("turns each page as its line asks, in the words it asks with", async () => {
  const said = await saved(([one = "", two = "", three = ""]) => [
    `${one} · rotate 90 degrees clockwise`,
    two.replace(" · Letter portrait", " · Letter portrait · turned upside down"),
    `${three} turn left`,
    'page 1 of "ragstone.pdf" turn 90',
  ]);
  expect([said.exit, rotations(said.file)]).toEqual([0, [90, 180, 270, 90]]);
  expect(said.text).toContain(
    'Turned as a reader sees it: page 1 (its page 1) a quarter turn right; page 2 (its page 2) half a turn; page 3 (its page 3) a quarter turn left; page 4 (page 1 of "ragstone.pdf") a quarter turn right.',
  );
});

it("refuses a page line that asks for something else, naming it, and writes nothing of the list", async () => {
  const said = await saved(([one = "", two = "", three = ""]) => [three, `${one} · landscape`, two]);
  expect([said.exit, rotations(said.file)]).toEqual([1, [0, 0, 0]]);
  expect(said.text).toContain(
    'page-order.md line 2 page 1: "landscape" is not something a page line does: a page is moved, taken out, or turned with `· turn right`, `· turn left` or `· turn over` at the line\'s end, and its other words stay as page-order.md gave them.',
  );
  expect(folderLines(said.file, "page-order.md")[1]).toMatch(/· landscape$/u);
});
