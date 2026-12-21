// A refusal names the line it is about: the new line whose [ ] names a style the document lacks, though new lines
// beside it go in with it; and in styles.md, ao's own help lines, which a save writes anew, ask nothing when removed.
import { chmodSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const stylesOf = (file: string): string => join(`${file}.ao`, "styles.md");
const HELP = /^(To change a style's look|To space or mark|Defined, on no line yet)/u;

/** A new file whose body is `lines`, before its end line, unsaved. */
async function fresh(name: string, lines: readonly string[]): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    `${(ls[0] ?? "").trim()} ${lines[0] ?? ""}`,
    ...lines.slice(1),
    ...ls.filter((l) => l.includes("⟦end of")),
  ]);
  return file;
}

it("a new line naming a style the document lacks is named by its own line, not its run's first", async () => {
  const file = await fresh("Newt census.docx", [
    "[Title] Newt census",
    "Counted in May.",
    "[Gauge] Forty-one newts",
    "Thanks to all helpers.",
  ]);
  const saved = await runAo(["save", file], {});
  expect(saved.text).toContain('body.md line 3: the document has no paragraph style "Gauge"');
  expect(saved.text).not.toMatch(/body\.md line [12]: the document has no paragraph style/u);
});

it("removing ao's help lines from styles.md asks nothing, and the save writes the body", async () => {
  const file = await fresh("Newt tally.docx", ["[Title] Newt tally", "Counted in May."]);
  const path = stylesOf(file);
  const lines = readFileSync(path, "utf8").split("\n");
  expect(lines.filter((l) => HELP.test(l))).toHaveLength(2);
  writeFileSync(path, lines.filter((l) => !HELP.test(l)).join("\n"));
  const saved = await runAo(["save", file], {});
  expect(saved.exit).toBe(0);
  expect(saved.text).not.toContain("Only a style's line here takes a change");
  expect(readFileSync(path, "utf8")).toMatch(/^To change a style's look/mu);
});

it("a table's line deleted from styles.md, with a help line, is named where it was, a line the file has", async () => {
  const table =
    '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>reeds</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
  const file = wordFile(
    "Tarn log.docx",
    `<w:p><w:r><w:t>Newts seen.</w:t></w:r></w:p>${table}<w:p/>`,
  );
  await runAo(["open", file], {});
  const path = stylesOf(file);
  chmodSync(path, 0o644);
  const lines = readFileSync(path, "utf8").split("\n");
  const at = lines.findIndex((l) => l.startsWith("table "));
  expect(at).toBeGreaterThan(0);
  writeFileSync(path, lines.filter((l, k) => k !== at && !HELP.test(l)).join("\n"));
  const saved = await runAo(["save", file], {});
  const where = lines.slice(0, at).filter((l) => !HELP.test(l)).length + 1;
  expect(saved.text).toContain(`styles.md line ${where}: Only a style's line here takes a change`);
});
