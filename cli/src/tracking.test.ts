// Tracking follows the file's own Track Changes setting, or --track, not whether the file holds pending changes.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const PENDING =
  '<w:p><w:r><w:t xml:space="preserve">The gala was held on </w:t></w:r><w:ins w:id="1" w:author="Sam Reyes" w:date="2026-10-01T00:00:00Z"><w:r><w:t>Friday</w:t></w:r></w:ins><w:r><w:t xml:space="preserve"> at the pool.</w:t></w:r></w:p><w:p><w:r><w:t>Names were taken at the door.</w:t></w:r></w:p>';

const readme = (file: string): string => readFileSync(join(`${file}.ao`, "README.md"), "utf8");
const agentChanges = (file: string): number =>
  (mainXml(file).match(/w:author="Agent"/gu) ?? []).length;

describe("tracking", () => {
  it("a file with pending changes and Track Changes off takes edits directly", async () => {
    const file = wordFile("Report.docx", PENDING);
    await runAo(["open", file], {});
    expect(readme(file)).toContain("Tracked changes off");
    editBody(file, (lines) => lines.map((l) => l.replace("taken at the door", "not kept")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(bodyLines(file).some((l) => l.includes("Names were not kept."))).toBe(true);
    expect(agentChanges(file)).toBe(0);
  });

  it("--track turns tracking on, and the guide says that it did", async () => {
    const file = wordFile("Report.docx", PENDING);
    await runAo(["open", file, "--track"], {});
    expect(readme(file)).toContain("Tracked changes on, as --track asked");
    editBody(file, (lines) => lines.map((l) => l.replace("taken at the door", "not kept")));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(agentChanges(file)).toBeGreaterThan(0);
  });

  it("a save that accepts more than a hundred pending changes leaves the folder readable", async () => {
    const one = (i: number): string =>
      `<w:p><w:r><w:t xml:space="preserve">Item ${i} was </w:t></w:r><w:ins w:id="${i + 1}" w:author="Sam Reyes" w:date="2026-10-01T00:00:00Z"><w:r><w:t>moved</w:t></w:r></w:ins></w:p>`;
    const file = wordFile("Report.docx", Array.from({ length: 101 }, (_, i) => one(i)).join(""));
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace(/^(\s*)↳ pending /u, "$1↳ accept ")));
    expect(bodyLines(file).filter((l) => l.includes("↳ accept ")).length).toBe(101);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(mainXml(file)).not.toContain("<w:ins ");
    const again = await runAo(["open", file], {});
    expect({ exit: again.exit, text: again.text.slice(0, 200) }).toMatchObject({ exit: 0 });
  });

  it("accepting a paragraph mark's deletion joins the paragraphs and leaves the folder readable", async () => {
    const joined =
      '<w:p><w:pPr><w:rPr><w:del w:id="5" w:author="Sam Reyes" w:date="2026-10-01T00:00:00Z"/></w:rPr></w:pPr><w:r><w:t xml:space="preserve">First half </w:t></w:r></w:p>';
    const file = wordFile("Report.docx", `${joined}<w:p><w:r><w:t>second half.</w:t></w:r></w:p>`);
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace(/^(\s*)↳ pending /u, "$1↳ accept ")));
    expect(bodyLines(file).filter((l) => l.includes("↳ accept ")).length).toBe(1);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(bodyLines(file).some((l) => l.endsWith(" First half second half."))).toBe(true);
    expect((await runAo(["open", file], {})).exit).toBe(0);
  });
});
