// ao look names a table whose last columns fall off the drawn page, the session's own or the file's, with the widths
// that fit it, and none once they are written. It runs the real soffice, SOFFICE or the one on the PATH.
import { rmSync } from "node:fs";
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeCopies);

it("names a table that runs off its page, until its widths fit it", async () => {
  const file = written("Coracles.docx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], env);
  editBody(file, (ls) => [
    "[fixed columns · widths 200 pt, 200 pt, 200 pt] ⟦table⟧",
    "| Coracle | Half | Whole |",
    "| Dunlin | 4 | 14 |",
    "",
    "Ask at the hut.",
    ...ls.filter((l) => l.includes("⟦end of the document⟧")),
  ]);
  await runAo(["save", file], env);
  const look = await runAo(["look", file], env);
  const said = look.text.split("\n").find((l) => / pt wide where /u.test(l)) ?? "";
  expect(said).toMatch(/^table \{\w{6}\} is 600 pt wide where the page's text is 468 pt, so its last column runs off the page: /u);
  const fit = /\[(widths [^\]]+)\]/u.exec(said)?.[1] ?? "";
  editBody(file, (ls) => ls.map((l) => l.replace(/widths [^\]·]*pt(?=[\] ])/u, fit)));
  await runAo(["save", file], env);
  const again = await runAo(["look", file], env);
  expect(again.exit).toBe(0);
  expect(again.text).not.toMatch(/ pt wide where /u);
}, 240_000);
