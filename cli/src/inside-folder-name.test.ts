// A command run from a shell that stands inside a document's folder, naming the document by its bare name, works on
// the document beside the folder: an agent that went into the folder to edit its lines saves from there.
import { spawnSync } from "node:child_process";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";
import { builtAo } from "./testing/built.ts";

afterEach(removeCopies);

const MAIN = builtAo();

const ao = (cwd: string, ...args: string[]): { status: number | null; out: string } => {
  const run = spawnSync(process.execPath, [MAIN, ...args], { cwd, encoding: "utf8", env: { ...process.env, PATH: "" } });
  return { status: run.status, out: `${run.stdout}${run.stderr}` };
};

it("saves and closes the document named by its bare name from inside its folder", async () => {
  const file = wordFile("Tarn notes.docx", "<w:p><w:r><w:t>The tarn is cleared in May.</w:t></w:r></w:p>");
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const folder = `${file}.ao`;
  const body = join(folder, "body.md");
  writeFileSync(body, readFileSync(body, "utf8").replace("in May", "in June"));
  const saved = ao(folder, "save", basename(file));
  expect(saved).toEqual({ status: 0, out: expect.stringContaining("Saved Tarn notes.docx: 1 change") });
  const deep = join(folder, "work", "drafts");
  mkdirSync(deep, { recursive: true });
  writeFileSync(body, readFileSync(body, "utf8").replace("in June", "in July"));
  expect(ao(deep, "save", basename(file))).toEqual({ status: 0, out: expect.stringContaining("Saved Tarn notes.docx: 1 change") });
  const closed = ao(folder, "close", basename(file));
  expect(closed.out).not.toContain("Nothing to close");
  expect({ status: closed.status, body: existsSync(body) }).toEqual({ status: 0, body: false });
});

it("still says no file for a bare name that is not the folder's document", async () => {
  const file = wordFile("Scree notes.docx", "<w:p><w:r><w:t>The scree is cleared in March.</w:t></w:r></w:p>");
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const folder = `${file}.ao`;
  const other = ao(folder, "save", "Fescue notes.docx");
  expect(other).toEqual({ status: 2, out: expect.stringContaining(`ao: no file ${join(folder, "Fescue notes.docx")}`) });
});
