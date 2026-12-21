// ao look of a file that is not there answers with one line and exit 2, whatever its kind: for a workbook it printed
// the error's stack.
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";

const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

it.each(["docx", "xlsx", "pptx", "pdf"])("answers one line for a .%s that is not there", async (kind) => {
  const file = join(dir, `Withy.${kind}`);
  const said = await runAo(["look", file], { PATH: "" }).catch((e: unknown) => ({ exit: null, text: String(e) }));
  expect(said).toMatchObject({ exit: 2, text: `ao: no file ${file}` });
});
