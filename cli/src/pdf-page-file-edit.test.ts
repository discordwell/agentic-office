// An edit to a page's file, a new file renamed over it as an editor saves, is written onto the page by the save, and a
// close refuses while it stands, as it does for any edit no save took; neither drops the edit without a word.
import { existsSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pages } from "./testing/stamp-pages.ts";

afterEach(removeCopies);

const sheet = (): Uint8Array =>
  pages([
    [
      "0 g BT /F1 11 Tf 72 700 Td (The penstock opens at 35 turns of the windlass.) Tj ET",
      "0 g BT /F1 11 Tf 72 684 Td (Oil the windlass in the first week of the month.) Tj ET",
    ].join("\n"),
  ]);

async function edited(): Promise<{ file: string; page: string; laid: string }> {
  const file = written("Penstock card.pdf", sheet());
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const page = join(`${file}.ao`, "pages", "01.md");
  const laid = readFileSync(page, "utf8");
  expect(laid).toContain("35 turns");
  // As an editor saves: a new file renamed over the old one.
  writeFileSync(`${page}.new`, laid.replace("35 turns", "53 turns"));
  renameSync(`${page}.new`, page);
  return { file, page, laid };
}

it("writes an edit to a page's file onto the page, and lays the file out from it", async () => {
  const { file, page, laid } = await edited();
  const before = readFileSync(file);
  const save = await runAo(["save", file], {});
  expect({
    exit: save.exit,
    named: /pages\/01\.md line \d+: "35" is "53" now/u.test(save.text),
    page: readFileSync(page, "utf8") === laid.replace("35 turns", "53 turns"),
    file: readFileSync(file).equals(before),
  }).toEqual({ exit: 0, named: true, page: true, file: false });
  const close = await runAo(["close", file], {});
  expect({ exit: close.exit, folder: existsSync(`${file}.ao`) }).toEqual({ exit: 0, folder: false });
});

it("refuses to close while an edit to a page's file stands", async () => {
  const { file, page } = await edited();
  const close = await runAo(["close", file], {});
  expect({
    exit: close.exit,
    named: close.text.includes("holds edits no save took: pages/01.md"),
    kept: readFileSync(page, "utf8").includes("53 turns"),
  }).toEqual({ exit: 1, named: true, kept: true });
});
