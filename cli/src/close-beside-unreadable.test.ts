// A close beside folders ao may not read closes its own file all the same: another file's folder or drawn pages, and
// the folder for scratch files, count as holding nothing where they cannot be read, and what can be read beside them is
// still named. A folder of the file's own that cannot be removed is named with how to remove it.
import { chmodSync, existsSync, mkdirSync, writeFileSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

const shut: string[] = [];
afterEach(() => {
  for (const dir of shut.splice(0)) if (existsSync(dir)) chmodSync(dir, 0o755);
  removeCopies();
});

/** What the command prints and its exit code, an error it throws as the command says it, exit 2. */
const ao = async (...args: string[]): Promise<{ exit: number; text: string }> => {
  try {
    return await runAo(args, { PATH: "" });
  } catch (e) {
    return { exit: 2, text: `ao: ${String(e)}` };
  }
};

/** A folder with a file in it that nobody may read, list or write in. */
function unreadable(dir: string): void {
  mkdirSync(dir, { recursive: true });
  writeFileSync(join(dir, "kept.txt"), "");
  chmodSync(dir, 0);
  shut.push(dir);
}

/** Three new files of `kind` open in one folder. */
async function three(kind: string): Promise<string[]> {
  const dir = dirname(written("seed.txt", new Uint8Array()));
  const files = ["Gull tally", "Plover tally", "Skua tally"].map((n) => join(dir, `${n}.${kind}`));
  for (const f of files) expect((await ao("new", f)).exit).toBe(0);
  return files;
}

// A user who may read every folder has none that cannot be read.
const asRoot = process.getuid?.() === 0;

it.skipIf(asRoot).each(["docx", "pptx", "xlsx"])("closes a %s beside another file's folder it may not read", async (kind) => {
  const [file = "", other = "", third = ""] = await three(kind);
  unreadable(`${other}.ao`);
  const closed = await ao("close", file);
  expect(closed.exit, closed.text).toBe(0);
  expect(closed.text).toMatch(/^Closed: /u);
  expect(closed.text).toContain(`Still open in this folder: "${basename(third)}": ao close it once its work is done.`);
  expect([file, other].map((f) => existsSync(`${f}.ao`))).toEqual([false, true]);
});

it.skipIf(asRoot).each([
  ["another file's folder that holds one", (other: string) => join(`${other}.ao`, "sub")],
  ["another file's drawn pages", (other: string) => `${other}.pages`],
  ["the folder for scratch files", (other: string) => join(dirname(other), "work")],
  ["a folder inside the one for scratch files", (other: string) => join(dirname(other), "work", "sub")],
])("closes a file beside a folder it may not read: %s", async (_, at) => {
  const [file = "", other = ""] = await three("docx");
  unreadable(at(other));
  const closed = await ao("close", file);
  expect(closed.exit, closed.text).toBe(0);
  expect(closed.text).toMatch(/^Closed: /u);
  expect(closed.text).toContain(`"${basename(other)}"`);
});

it.skipIf(asRoot)("names its own drawn pages that cannot be removed, and closes once they can", async () => {
  const [file = ""] = await three("docx");
  unreadable(`${file}.pages`);
  const closed = await ao("close", file);
  expect(closed.exit).toBe(1);
  expect(closed.text).toBe(
    `Not closed: ${file}.pages/ cannot be removed; ${file}.ao/ is. Run chmod -R u+rwX "${file}.pages", then ao close "${basename(file)}" again.`,
  );
  chmodSync(`${file}.pages`, 0o755);
  const again = await ao("close", file);
  expect({ exit: again.exit, there: existsSync(`${file}.pages`) }).toEqual({ exit: 0, there: false });
  expect(again.text).toMatch(/^Closed: /u);
});
