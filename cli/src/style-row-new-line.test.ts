// A style line typed in styles.md for a style no paragraph had, which a line of the same save takes, is written in
// that save, as is a style's own line changed in a save that keeps none of its paragraphs but gives it new ones: the
// body's lines take the style first, then the style its look, so a new document needs no second save for the looks of
// the styles its new lines name.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const TITLE = "[Title]     Constantia 26 · colour 1F3864 · 6 pt after";
const SUBTITLE = "[Subtitle]  Constantia 14 italic · colour 595959 · 12 pt after";

/** A new file whose body is `lines` and whose styles.md has `rows` after its no-marker row, unsaved. */
async function moths(lines: readonly string[], rows: readonly string[]): Promise<string> {
  const file = written("Moth nights.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    `${(ls[0] ?? "").trim()} ${lines[0] ?? ""}`,
    ...lines.slice(1),
    ...ls.filter((l) => l.includes("⟦end of")),
  ]);
  const path = join(`${file}.ao`, "styles.md");
  const had = readFileSync(path, "utf8").split("\n");
  const at = had.findIndex((l) => l.startsWith("no marker")) + 1;
  writeFileSync(path, [...had.slice(0, at), ...rows, ...had.slice(at)].join("\n"));
  return file;
}

/** The w:style element of `id` in the saved file's styles part. */
const styleXml = (file: string, id: string): string =>
  new RegExp(`<w:style [^>]*w:styleId="${id}"[^>]*>[\\s\\S]*?</w:style>`, "u").exec(
    mainXml(file, "/word/styles.xml"),
  )?.[0] ?? "";

it("one save writes the body and the looks of the styles its lines first take", async () => {
  const file = await moths(
    ["[Title] Moth nights", "[Subtitle] Two traps by the hedge", "We counted at dusk."],
    [TITLE, SUBTITLE],
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toContain("waits for the save");
  // The style's change says the look it ends with, so no note says the look it first had.
  expect(saved.text).toContain('note: style "Title"');
  expect(saved.text).not.toContain("Title is new to this document");
  const title = styleXml(file, "Title");
  expect(title).toContain('w:ascii="Constantia"');
  expect(title).toContain('<w:sz w:val="52"/>');
  expect(title).toContain('<w:color w:val="1F3864"/>');
  const subtitle = styleXml(file, "Subtitle");
  expect(subtitle).toContain('w:ascii="Constantia"');
  expect(subtitle).toMatch(/<w:i\/>|<w:i w:val="(?:1|true|on)"\/>/u);
  expect(subtitle).toContain('<w:color w:val="595959"/>');
  const rows = readFileSync(join(`${file}.ao`, "styles.md"), "utf8");
  expect(rows).toMatch(/^\[Title\] +Constantia 26 · colour 1F3864 · 6 pt after .*1 line$/mu);
  expect(rows).toMatch(
    /^\[Subtitle\] +Constantia 14 italic · colour 595959 · 12 pt after .*1 line$/mu,
  );
});

it("a style's own line changed with a body that keeps none of its paragraphs is written through the new ones", async () => {
  const file = await moths(
    ["[Title] Moth nights", "We counted at dusk.", "The trap stood by the hedge."],
    [],
  );
  const path = join(`${file}.ao`, "styles.md");
  const had = readFileSync(path, "utf8");
  expect(had).toMatch(/^no marker +Normal · Calibri 11 · /mu);
  writeFileSync(path, had.replace(/^(no marker +Normal · )Calibri 11 · /mu, "$1Constantia 12 · "));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).not.toContain("waits for the save");
  const normal = styleXml(file, "Normal");
  expect(normal).toContain('w:ascii="Constantia"');
  expect(normal).toContain('<w:sz w:val="24"/>');
  const rows = readFileSync(path, "utf8");
  expect(rows).toMatch(/^no marker +Normal · Constantia 12 · .*2 lines$/mu);
});

it("a style line for a style no line of the save takes is written, and so is the body", async () => {
  const file = await moths(["Moth nights", "We counted at dusk."], [TITLE]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(styleXml(file, "Title")).toContain('w:ascii="Constantia"');
  expect(saved.text).toContain('new line "We counted at dusk."');
});
