// A save's decisions share batches of up to a hundred: each ↳ line still saves as its own receipt line, naming its own
// change, and the rest stay pending.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const ins = (id: number, who: string, words: string): string =>
  `<w:ins w:id="${id}" w:author="${who}" w:date="2026-01-05T10:00:00Z"><w:r><w:t>${words}</w:t></w:r></w:ins>`;
const clause = (k: number, who: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">Clause ${k} reads </w:t></w:r>${ins(k, who, `term ${k}`)}</w:p>`;

describe("decisions in one save", () => {
  it("accepts each change its line names, says each on its own line, and leaves the others pending", async () => {
    const file = wordFile(
      "Draft.docx",
      [clause(1, "Editor"), clause(2, "Reviewer"), clause(3, "Editor"), clause(4, "Editor")].join(
        "",
      ),
    );
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) =>
        /↳ pending .*by Editor,/u.test(l) ? l.replace("↳ pending ", "↳ accept ") : l,
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const lines = saved.text.split("\n").filter((l) => l.includes("accepted"));
    expect(lines).toHaveLength(3);
    for (const l of lines) expect(l.match(/rev:\d+/gu)).toHaveLength(1);
    const xml = mainXml(file);
    expect(xml.match(/<w:ins /gu)).toHaveLength(1);
    expect(xml).toContain('w:author="Reviewer"');
    expect(bodyLines(file).filter((l) => l.includes("↳ pending"))).toHaveLength(1);
  });

  // Every decision in one batch can be more than the journal holds, and every later command on the file would then
  // stop at "sidecar.json is not ao's state".
  it("a save of more decisions than a batch holds leaves the folder ao can go on with", async () => {
    const MANY = 103;
    const file = wordFile(
      "Draft.docx",
      Array.from({ length: MANY }, (_, k) => clause(k + 1, "Editor")).join(""),
    );
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace("↳ pending ", "↳ accept ")));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain(`${MANY} changes`);
    expect(mainXml(file)).not.toContain("<w:ins ");
    const again = await runAo(["save", file], {});
    expect(again.text).not.toMatch(/not ao's state|Error/u);
    expect(again.exit).toBe(0);
  });
});
