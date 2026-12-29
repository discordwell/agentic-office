// Work that left nothing wrong closes at once, and so does a file that something else than ao wrote last, whatever that
// took out of it.
import { copyFileSync, mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

const dirs: string[] = [];
afterEach(() => {
  removeCopies();
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});
/** ao in a session of its own, whose documents it lists in a folder of the test's. */
function inSession(): (...args: string[]) => Promise<{ exit: number; text: string }> {
  const data = mkdtempSync(join(tmpdir(), "ao-checked-"));
  dirs.push(data);
  return (...args) => runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: "checked-test", AO_DATA: data });
}

const cells = (...texts: string[]): string =>
  `<w:tr>${texts.map((t) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`).join("")}</w:tr>`;
const RENTS = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${cells("Plot", "Rent")}${cells("North", "240")}</w:tbl>`;
const FIRST = para("The orchard is let by the season to one grower.");
const LAST = para("The gate is locked at dusk.");
const lettings = (): string => wordFile("Lettings.docx", FIRST + RENTS + LAST, para("Plots to let"));

describe("work on a file that something else than ao wrote", () => {
  it("is let go and closed at once whatever that took out, as it may be a person's change", async () => {
    const ao = inSession();
    const file = lettings();
    await ao("open", file);
    copyFileSync(wordFile("Lettings.docx", FIRST + LAST, para("Plots to let")), file);
    expect((await ao("pending", "--session", "checked-test")).exit).toBe(0);
    expect((await ao("close", file)).exit).toBe(0);
  });

  it("closes at once where nothing is wrong with what was written", async () => {
    const ao = inSession();
    const file = lettings();
    await ao("open", file);
    copyFileSync(wordFile("Lettings.docx", `${FIRST}${para("Dogs stay on the lead.")}${RENTS}${LAST}`, para("Plots to let")), file);
    expect((await ao("close", file)).exit).toBe(0);
  });
});

describe("work on a file that only ao wrote", () => {
  it("closes at once where the saves left nothing wrong", async () => {
    const ao = inSession();
    const file = lettings();
    await ao("open", file);
    editBody(file, (lines) => lines.map((l) => l.replace("at dusk", "at nine")));
    expect((await ao("save", file)).exit).toBe(0);
    expect((await ao("close", file)).exit).toBe(0);
  });
});
