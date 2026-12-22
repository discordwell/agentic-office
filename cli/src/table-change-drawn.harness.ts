// LibreOffice opens a file whose table's own properties a tracked save changed, the change in Word's form (the
// w:tblPrChange, and a change in every row and cell), and draws it as it draws the same change saved directly. It runs
// the real soffice, SOFFICE or the one on the PATH.
import { createHash } from "node:crypto";
import { readdirSync, readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { decodePng } from "@agentic-office/service/core/pdf/projection";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { tableChanges } from "./testing/table-change.ts";
import { mainXml } from "./testing/word.ts";

let env: NodeJS.ProcessEnv = {};
let base: Uint8Array;
beforeAll(async () => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
  const file = written("Dallowmere.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], env)).exit).toBe(0);
  editBody(file, (ls) => [
    "Dallowmere stock",
    "[widths 120 pt, 120 pt, 120 pt] ⟦table⟧",
    "| Zelvory | Pruntle | Wexmoor |",
    "| Skelp | 4 | 9 |",
    "| Vintrel | 7 | 2 |",
    ...ls.filter((l) => l.includes("⟦end of the document⟧")),
  ]);
  // A file ao new made that nobody looked at closes at the second call, after its pages are shown.
  await runAo(["save", file, "--close"], env);
  expect((await runAo(["close", file], env)).exit).toBe(0);
  base = new Uint8Array(readFileSync(file));
});
afterEach(removeCopies);

/** What a drawing shows: beside its pixels it holds which version of the file it is of. */
function shows(png: string): string {
  const { width, height, rgb } = decodePng(new Uint8Array(readFileSync(png)));
  return `${width} x ${height} ${createHash("sha256").update(rgb).digest("hex")}`;
}

/** The table saved with `word` on its line, tracked or not, and its pages as ao look draws them. */
async function drawn(word: string, track: boolean): Promise<{ xml: string; pages: string[] }> {
  const file = written("Dallowmere.docx", base);
  await runAo(["open", file], env);
  editBody(file, (ls) => ls.map((l) => l.replace(/\] ⟦table\b/u, ` · ${word}] ⟦table`)));
  const saved = await runAo(["save", file, ...(track ? ["--track"] : []), "--close"], env);
  expect(saved.exit, saved.text).toBe(0);
  const out = join(file, "..", "drawn");
  const look = await runAo(["look", file, "--out", out], env);
  expect(look.exit, look.text).toBe(0);
  const pages = readdirSync(out)
    .filter((f) => f.endsWith(".png"))
    .sort()
    .map((f) => shows(join(out, f)));
  return { xml: mainXml(file), pages };
}

describe("a table's tracked change of its own properties, drawn by LibreOffice", () => {
  for (const word of ["no lines", "fixed columns", "gutter 12 pt", "width 80%", "Normal Table"])
    it(`by ${word} is drawn as the same change saved directly`, async () => {
      const tracked = await drawn(word, true);
      expect(tableChanges(tracked.xml)).toMatchObject([{ missing: [] }]);
      const direct = await drawn(word, false);
      expect(tracked.pages.length).toBeGreaterThan(0);
      expect(tracked.pages).toEqual(direct.pages);
    });
});
