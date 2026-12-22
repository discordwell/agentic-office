// A command on a file whose folder this user may not read or write names the folder in one line and says what gives the
// right back, exit 2, for each command and kind of file; with the right back, the same command goes on. A folder that
// takes no new file is named so too.
import { chmodSync, existsSync } from "node:fs";
import { basename, dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

const shut: string[] = [];
afterEach(() => {
  for (const dir of shut.splice(0)) if (existsSync(dir)) chmodSync(dir, 0o755);
  removeCopies();
});

const ao = (...args: string[]) => runAo(args, { PATH: "" });

/** `dir` with only these rights, until the test ends. */
function only(dir: string, mode: number): void {
  chmodSync(dir, mode);
  shut.push(dir);
}

async function made(kind: string): Promise<string> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), `gull tally.${kind}`);
  expect((await ao("new", file)).exit).toBe(0);
  return file;
}

// A user who may read every folder has none that cannot be read.
const asRoot = process.getuid?.() === 0;

it.skipIf(asRoot).each(
  ["docx", "pptx", "xlsx"].flatMap((kind) => ["open", "save", "undo", "close"].map((verb) => [verb, kind] as const)),
)("%s of a %s whose folder may not be read says what to run", async (verb, kind) => {
  const file = await made(kind);
  only(`${file}.ao`, 0);
  expect(await ao(verb, file)).toEqual({
    exit: 2,
    text: `ao: you may not read or write ${file}.ao/. Run chmod -R u+rwX "${file}.ao", then ao ${verb} "${basename(file)}" again.`,
  });
  chmodSync(`${file}.ao`, 0o755);
  expect((await ao(verb, file)).text).not.toMatch(/may not read/u);
});

it.skipIf(asRoot)("a folder inside it, or its hidden one, that may not be read is answered the same", async () => {
  const file = await made("pptx");
  for (const inside of [".state", "slides"]) {
    only(join(`${file}.ao`, inside), 0);
    const { exit, text } = await ao("save", file);
    expect({ exit, text }).toEqual({ exit: 2, text: expect.stringContaining(`Run chmod -R u+rwX "${file}.ao", then`) });
    chmodSync(join(`${file}.ao`, inside), 0o755);
  }
});

it.skipIf(asRoot)("a file in a folder that takes no new one is opened elsewhere", async () => {
  const file = await made("pptx");
  expect((await ao("close", file)).exit).toBe(0);
  only(dirname(file), 0o555);
  const { exit, text } = await ao("open", file);
  chmodSync(dirname(file), 0o755);
  expect({ exit, text }).toEqual({
    exit: 2,
    text: `ao: you may not write in ${dirname(file)}/, the folder ${basename(file)} is in: copy ${basename(file)} to a folder of your own and ao open it there.`,
  });
});
