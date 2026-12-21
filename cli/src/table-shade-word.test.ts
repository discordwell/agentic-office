// A fill typed on a table's line, as "header shaded D9E2F3", is no table style's name: the refusal says on the table's
// own line that a cell's fill goes in its [ ] on its row's line; and a new table's line naming a style the document
// lacks is refused on that line alone, not on every line of the save.
import { rmSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const ROWS = ["| Insect | Count |", "| Gnat | 4 |", "| Midge | 7 |"];

/** A new file whose body is a heading, a table under `head` on line 2, and a closing line. */
async function gnatLog(head: string, rows: readonly string[] = ROWS): Promise<string> {
  const file = written("Gnat log.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    `${(ls[0] ?? "").trim()} Gnat log`,
    head,
    ...rows,
    "Counted at dusk.",
    ...ls.filter((l) => l.includes("⟦end of")),
  ]);
  return file;
}

/** The receipt's problem lines, "body.md line N: …", after its list of what was not written. */
const problemLines = (text: string): string[] =>
  text
    .slice(Math.max(text.indexOf("Not written"), text.indexOf("Not saved"), 0))
    .split("\n")
    .filter((l) => /^- body\.md line \d+: /u.test(l));

it("a header shade on a new table's line is refused there, with where a cell's fill goes", async () => {
  const file = await gnatLog("[widths 120 pt, 80 pt · header shaded D9E2F3] ⟦table⟧");
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(1);
  const problems = problemLines(saved.text);
  expect(problems, saved.text).toHaveLength(1);
  expect(problems[0]).toMatch(/^- body\.md line 2: \[header shaded D9E2F3\]/u);
  expect(problems[0]).toContain("| [shaded D9E2F3] Insect | [shaded D9E2F3] Count |");
  expect(saved.text).toContain("write instead: [widths 120 pt, 80 pt] ⟦table⟧");
});

it("a new table's line naming a style the document lacks is refused on that line alone", async () => {
  const file = await gnatLog("[Fancy Grid] ⟦table⟧");
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(1);
  const problems = problemLines(saved.text);
  expect(problems, saved.text).toHaveLength(1);
  expect(problems[0]).toContain('body.md line 2: the document has no table style "Fancy Grid"');
});

it("a shade on an old table's line is refused with where a cell's fill goes", async () => {
  const cell = (t: string): string => `<w:tc><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
  const table = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell("Insect")}${cell("Count")}</w:tr><w:tr>${cell("Gnat")}${cell("4")}</w:tr></w:tbl>`;
  const file = wordFile(
    "Midge tally.docx",
    `<w:p><w:r><w:t>Midge tally</w:t></w:r></w:p>${table}<w:p/>`,
  );
  await runAo(["open", file], {});
  const at = bodyLines(file).findIndex((l) => l.includes("⟦table"));
  editBody(file, (ls) =>
    ls.map((l, k) => (k === at ? l.replace("⟦table", "[shaded D9E2F3] ⟦table") : l)),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(1);
  const problems = problemLines(saved.text);
  expect(problems, saved.text).toHaveLength(1);
  expect(problems[0]).toContain(`body.md line ${at + 1}: `);
  expect(problems[0]).toContain("[shaded D9E2F3]");
  expect(problems[0]).toContain("row's line");
});

it("a new table's header cells take their fill in the save that makes the table", async () => {
  const file = await gnatLog("[widths 120 pt, 80 pt] ⟦table⟧", [
    "| [shaded D9E2F3] Insect | [shaded D9E2F3] Count |",
    ...ROWS.slice(1),
  ]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(mainXml(file).match(/<w:shd [^>]*w:fill="D9E2F3"\/>/gu)).toHaveLength(2);
});
