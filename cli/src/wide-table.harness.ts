// ao look names a table whose last columns fall off the drawn page, the session's own or the file's, and one whose
// column breaks a word inside the word, with the widths that mend it, and none once they are written. It runs the real
// soffice, SOFFICE or the one on the PATH.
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

const CASES = [
  {
    name: "a table that runs off its page",
    widths: "200 pt, 200 pt, 200 pt",
    said: /^table \{\w{6}\} is 600 pt wide where the page's text is 468 pt, so its last column runs off the page: /u,
  },
  {
    name: "a word that its column breaks",
    widths: "34 pt, 200 pt, 200 pt",
    said: /^table \{\w{6}\}: its column 1, 34 pt wide, is narrower than "Coracle", which Word breaks into "[A-Za-z]+" and "[a-z]+"/u,
  },
];

it.each(CASES)("names $name, until the widths it gives are written", async ({ widths, said }) => {
  const file = written("Coracles.docx", new Uint8Array());
  rmSync(file);
  await runAo(["new", file], env);
  editBody(file, (ls) => [
    `[fixed columns · widths ${widths}] ⟦table⟧`,
    "| Coracle | Half | Whole |",
    "| Dunlin | 4 | 14 |",
    "",
    "Ask at the hut.",
    ...ls.filter((l) => l.includes("⟦end of the document⟧")),
  ]);
  await runAo(["save", file], env);
  const look = await runAo(["look", file], env);
  const line = look.text.split("\n").find((l) => l.startsWith("table {")) ?? "";
  expect(line).toMatch(said);
  const fit = /\[(widths [^\]]+)\]/u.exec(line)?.[1] ?? "";
  editBody(file, (ls) => ls.map((l) => l.replace(/widths [^\]·]*pt(?=[\] ])/u, fit)));
  await runAo(["save", file], env);
  const again = await runAo(["look", file], env);
  expect(again.exit).toBe(0);
  expect(again.text).not.toMatch(/ pt wide/u);
}, 240_000);
