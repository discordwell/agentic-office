// A PDF an owner password locks, which opens without one: a page save keeps its encryption and what it asks of a
// reader, the pages brought in stored under its key too; where its permissions forbid page changes, the save says
// that, never that the file is signed. A new file, which could keep neither, is not made from one.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, pageMd, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

/** Two pages, "Lychgate keys, sheet one" and "sheet two", encrypted by qpdf with AES-128 and an owner password only. */
const lychgate = (name: "aes-pages" | "aes-no-pages"): Uint8Array =>
  readFileSync(new URL(`../../engine/service/src/core/pdf/objects/crypt/testing/${name}.pdf`, import.meta.url));
const ragstone = textPdf([{ lines: ["Ragstone wall"] }]);

const LOCKED = "encrypted (AES-128); opens without a password; the file allows filling forms and adding notes and page changes and forbids text changes";

/** page-order.md rewritten by `change` from its page lines, and the save's answer. */
async function saved(file: string, change: (lines: string[]) => string[]): Promise<{ exit: number; text: string }> {
  await runAo(["open", file], {});
  const order = join(`${file}.ao`, "page-order.md");
  writeFileSync(order, `${change(folderLines(file, "page-order.md").filter((l) => l.startsWith("{"))).join("\n")}\n`);
  return runAo(["save", file], {});
}

it("keeps the file's encryption when its pages change, and stores what it brings in under it", async () => {
  const f = besides({ "lychgate.pdf": lychgate("aes-pages"), "ragstone.pdf": ragstone })["lychgate.pdf"] ?? "";
  const said = await saved(f, ([, two = ""]) => [two, 'all of "ragstone.pdf"']);
  expect([said.exit, said.text.split("\n")[0]]).toEqual([0, "lychgate.pdf: 2 pages."]);
  const bytes = readFileSync(f).toString("latin1");
  expect([/\/Encrypt \d+ 0 R/u.test(bytes), bytes.includes("Ragstone wall")]).toEqual([true, false]);
  await runAo(["close", f], {});
  await runAo(["open", f], {});
  expect(readFileSync(join(`${f}.ao`, "README.md"), "utf8")).toContain(LOCKED);
  expect([pageMd(f, 1), pageMd(f, 2)]).toEqual([
    expect.stringContaining("Lychgate keys, sheet two"),
    expect.stringContaining("Ragstone wall"),
  ]);
});

it("says that the file's own permissions forbid a page change, not that it is signed", async () => {
  const f = besides({ "lychgate.pdf": lychgate("aes-no-pages") })["lychgate.pdf"] ?? "";
  const before = readFileSync(f);
  const said = await saved(f, ([one = ""]) => [one]);
  expect(said.exit).toBe(1);
  expect(said.text).toContain(
    "Not saved: lychgate.pdf is encrypted, and the permissions its owner set forbid a change to its pages, so its pages are as they were.",
  );
  expect(said.text).not.toMatch(/signed|ao new/u);
  expect(readFileSync(f).equals(before)).toBe(true);
});

it("makes no new file from a locked one, as the copy would hold its pages without the lock", async () => {
  const f = besides({ "ragstone.pdf": ragstone, "lychgate.pdf": lychgate("aes-pages") });
  const [a = "", b = ""] = Object.values(f);
  const made = join(dirname(a), "both.pdf");
  const said = await runAo(["new", made, "--from", a, b], {});
  expect([said.exit, existsSync(made)]).toEqual([2, false]);
  expect(said.text).toContain("lychgate.pdf is encrypted");
});
