// The guide of a Word file, its line on pages: a fault ao look flags, which names the setting that fixes it, is fixed
// before the reply, and the reply says why for one that is not. Read from the guide of a new file, as `ao new` lays
// it out.
import { readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

it("a Word file's guide has a fault ao look flags fixed before the reply, or said why not", async () => {
  const file = written("Memo.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  const pages = readFileSync(join(`${file}.ao`, "README.md"), "utf8")
    .split("\n")
    .find((l) => l.includes("ao look"));
  expect(pages).toMatch(/fix what it flags before you reply, or say why not/u);
});
