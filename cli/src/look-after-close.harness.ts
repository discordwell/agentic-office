// A look at a deck after ao close leaves beside the file only the drawings, says a close removes them, and ao close
// then removes them, as a look at a Word file or a workbook does. It runs the real soffice, SOFFICE or the one on the
// PATH.
import { existsSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const ao = async (...args: string[]): Promise<{ exit: number; text: string }> => {
  const soffice = sofficeOf(process.env);
  if (soffice === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  return runAo(args, { PATH: process.env["PATH"] ?? "", SOFFICE: soffice });
};

it("leaves only the drawings after a look at a closed deck, and close removes them", async () => {
  const file = written("Coot tallies.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  const slide = '# slide · layout "Title Only"\ntitle: Coot tallies\n';
  writeFileSync(join(`${file}.ao`, "slides", "02.md"), slide);
  // A file ao new made that nobody looked at closes at the second call, after its slides are shown.
  await ao("save", file, "--close");
  expect((await ao("close", file)).exit).toBe(0);
  const looks = [];
  for (const asked of [[], ["--pages", "2"], ["--near", "0.5"]]) {
    const { text } = await ao("look", file, ...asked);
    looks.push({ last: text.split("\n").at(-1), folder: existsSync(`${file}.ao`) });
  }
  const closed = await ao("close", file);
  expect({ looks, closed: closed.text, pages: existsSync(`${file}.pages`) }).toEqual({
    looks: [
      { last: `The drawings are in ${file}.pages/, which ao close removes.`, folder: false },
      { last: `The drawings are in ${file}.pages/, which ao close removes.`, folder: false },
      { last: expect.any(String), folder: false },
    ],
    closed: `Closed: ${file}.pages/ is removed.`,
    pages: false,
  });
});
