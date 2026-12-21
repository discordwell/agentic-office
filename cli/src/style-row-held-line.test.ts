// A save that writes part of what was typed holds back a new line it could not write, and the lines that go in with
// it. A styles.md line whose style only those held lines take goes in with them too: it stays in styles.md as
// typed, the receipt names it with the body's lines, and the save that writes the lines writes its look.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A new file with a header line typed, whose body is `lines` before its end line, unsaved. */
async function tides(lines: readonly string[]): Promise<string> {
  const file = written("Tide table.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of"))]);
  const header = join(`${file}.ao`, "header-footer.md");
  writeFileSync(header, `${readFileSync(header, "utf8")}[section 1 · header]\nSluice hut\n`);
  return file;
}
const stylesOf = (file: string): string => readFileSync(join(`${file}.ao`, "styles.md"), "utf8");
const setStyles = (file: string, edit: (lines: string[]) => string[]): void =>
  writeFileSync(join(`${file}.ao`, "styles.md"), edit(stylesOf(file).split("\n")).join("\n"));
const titleXml = (file: string, id: string): string =>
  new RegExp(`<w:style [^>]*w:styleId="${id}"[^>]*>[\\s\\S]*?</w:style>`, "u").exec(
    mainXml(file, "/word/styles.xml"),
  )?.[0] ?? "";

it("a typed style line stays, and is named, when the new lines that take its style are held", async () => {
  const file = await tides(["[Title] Spring tides", "[Quay Notice] High water at noon."]);
  setStyles(file, (ls) => {
    const at = ls.findIndex((l) => l.startsWith("no marker")) + 1;
    return [...ls.slice(0, at), "[Title]     Georgia 26 · colour 1F3864", ...ls.slice(at)];
  });
  const first = await runAo(["save", file], {});
  expect(first.exit, first.text).toBe(1);
  expect(first.text).toContain('new header of its section, in the Header style: "Sluice hut"');
  expect(first.text).toContain('the document has no paragraph style "Quay Notice"');
  expect(stylesOf(file)).toMatch(/^\[Title\] +Georgia 26 · colour 1F3864$/mu);
  const row = stylesOf(file).split("\n").findIndex((l) => l.startsWith("[Title]")) + 1;
  expect(first.text).toMatch(
    new RegExp(`also left as you wrote them[^\\n]*body\\.md line 1; styles\\.md line ${row}\\b`, "u"),
  );

  editBody(file, (ls) => ls.map((l) => l.replace("[Quay Notice] ", "")));
  const second = await runAo(["save", file], {});
  expect(second.exit, second.text).toBe(0);
  expect(second.text).not.toContain("Title is new to this document");
  expect(titleXml(file, "Title")).toContain('w:ascii="Georgia"');
  expect(titleXml(file, "Title")).toContain('<w:sz w:val="52"/>');
  expect(stylesOf(file)).toMatch(/^\[Title\] +Georgia 26 · colour 1F3864 .*1 line$/mu);
});

it("a style's own changed line stays when the new lines it would be written through are held", async () => {
  const file = await tides(["Spring tides", "[Quay Notice] High water at noon."]);
  expect(stylesOf(file)).toMatch(/^no marker +Normal · Calibri 11 · /mu);
  setStyles(file, (ls) => ls.map((l) => l.replace(/^(no marker +Normal · )Calibri 11 · /u, "$1Georgia 12 · ")));
  const first = await runAo(["save", file], {});
  expect(first.exit, first.text).toBe(1);
  expect(stylesOf(file)).toMatch(/^no marker +Normal · Georgia 12 · /mu);
  expect(first.text).toMatch(/also left as you wrote them[^\n]*styles\.md line \d+/u);

  editBody(file, (ls) => ls.map((l) => l.replace("[Quay Notice] ", "")));
  const second = await runAo(["save", file], {});
  expect(second.exit, second.text).toBe(0);
  expect(titleXml(file, "Normal")).toContain('w:ascii="Georgia"');
});
