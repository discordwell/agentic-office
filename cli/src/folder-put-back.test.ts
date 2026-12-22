// A save whose changes the file's own checks refuse as it closes writes nothing, and says that the folder's files are
// as the agent left them: they are, with the edits in them to save again. They had been laid out as the save would
// have left the file, the edits gone from their lines and pending changes shown that the file does not hold.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it, vi } from "vitest";
import { filesUnder } from "@agentic-office/host/store";
import type * as Package from "../../engine/service/src/core/checks/package.ts";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { run } from "./testing/word-links.ts";
import { wordFile } from "./testing/word.ts";

// No file is known that a save breaks, so the check of the written package is made to find a fault in each.
vi.mock("../../engine/service/src/core/checks/package.ts", async (original) => ({
  ...(await original<typeof Package>()),
  checkPackage: () => ({
    check: "package",
    state: "fail",
    statements: [{ kind: "package.duplicate_id", idKind: "revision", id: "7" }],
  }),
}));

afterEach(removeCopies);

const texts = (file: string): Record<string, string> =>
  Object.fromEntries(
    filesUnder(`${file}.ao`).map((p) => [p, readFileSync(join(`${file}.ao`, p), "utf8")]),
  );

it.each(SAVES)("saved $how: the folder is as the agent left it", async ({ flags }) => {
  const file = wordFile("Kiln rota.docx", `<w:p>${run("The kiln is lit at six.")}</w:p>`);
  const was = readFileSync(file);
  expect((await runAo(["open", file, ...flags], {})).exit).toBe(0);
  const laid = texts(file);
  editBody(file, ([first = "", ...rest]) => [first.replace("six", "seven[^1]"), "Bring gloves.", ...rest]);
  writeFileSync(join(`${file}.ao`, "notes.md"), "[^1]: Six in winter.\n");
  const left = texts(file);
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit).toBe(1);
  expect(out.text).toContain("nothing was written to Kiln rota.docx, and your files are as you left them");
  expect(out.text).toContain("broke the file's own structure");
  expect(readFileSync(file).equals(was)).toBe(true);
  expect(texts(file)).toEqual(left);
  expect((await runAo(["save", file, ...flags], {})).text).toBe(out.text);
  writeFileSync(join(`${file}.ao`, "body.md"), laid["body.md"] ?? "");
  expect((await runAo(["save", file, ...flags], {})).text).toContain("Nothing to save");
});
