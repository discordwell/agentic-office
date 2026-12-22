// The look words of a [ ] parted by commas, [12 pt before, 3 pt after], read as they do parted by " · ", on a
// paragraph, a heading, a cell's paragraph, a table's line and a style's line; a style whose name holds a comma keeps
// it, and one of a style and look words is refused with how the words are parted.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { newFile, styleXml } from "./testing/new-file.ts";
import { mainXml, wordFile, withStyles } from "./testing/word.ts";

afterEach(removeCopies);

const paraOf = (file: string, words: string): string =>
  [...mainXml(file).matchAll(/<w:p[ >](?:(?!<w:p[ >])[\s\S])*?<\/w:p>/gu)]
    .map((m) => m[0])
    .find((x) => x.includes(words)) ?? "";

it("spaces parted by a comma are written on a paragraph, a heading and a cell's second paragraph", async () => {
  const file = await newFile("Loom log.docx", [
    "[12 pt before, 3 pt after] The warp slipped.",
    "# [centered, 9 pt after] The weave",
    "",
    "| Bobbin | Twill |",
    "| 1 | loose ¶ [12 pt before, 3 pt after] tight |",
  ]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  for (const words of ["The warp slipped.", "tight"]) {
    const para = paraOf(file, words);
    expect(para, words).toMatch(/<w:spacing [^>]*w:before="240"/u);
    expect(para, words).toMatch(/<w:spacing [^>]*w:after="60"/u);
  }
  expect(paraOf(file, "The weave")).toContain('<w:jc w:val="center"/>');
  expect(bodyLines(file)[0]).toMatch(/\[12 pt before · 3 pt after\] The warp slipped\.$/u);
});

it("a table line's words and a style line's words parted by commas are written", async () => {
  const file = await newFile(
    "Loom log.docx",
    ["[Title] First warp", "", "[no lines, rows not split] ⟦table⟧", "| Bobbin | Twill |", "| 1 | loose |"],
    ["[Title]     Constantia 26, colour 1F3864, 6 pt after"],
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(mainXml(file)).toContain("<w:cantSplit/>");
  const title = styleXml(file, "Title");
  expect(title).toContain('w:ascii="Constantia"');
  expect(title).toContain('<w:color w:val="1F3864"/>');
  expect(title).toMatch(/w:after="120"/u);
});

it("a font's name and its size parted by a comma are that font", async () => {
  const file = await newFile("Loom log.docx", ["[Constantia, 14 pt, centered] The warp slipped."]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const para = paraOf(file, "The warp slipped.");
  expect(para).toContain('w:ascii="Constantia"');
  expect(para).toContain('<w:sz w:val="28"/>');
  expect(para).toContain('<w:jc w:val="center"/>');
});

it("tab stops keep their commas", async () => {
  const file = await newFile("Loom log.docx", ["[tabs 36 pt, 144 pt right] The warp slipped."]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(mainXml(file)).toMatch(/<w:tab [^>]*w:pos="2880"/u);
});

it("a style whose name holds a comma is still named whole", async () => {
  const file = wordFile("Loom log.docx", "<w:p><w:r><w:t>The warp slipped.</w:t></w:r></w:p>");
  withStyles(
    file,
    '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Loomnote"><w:name w:val="Loom,note"/><w:basedOn w:val="Normal"/></w:style>',
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.map((l) => l.replace("The warp", "[Loom,note] The warp")));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(mainXml(file)).toContain('<w:pStyle w:val="Loomnote"/>');
});

it("a style and look words parted by commas are refused with the sign that parts them, bold among them", async () => {
  const file = await newFile("Loom log.docx", ["[Subtitle, bold] The warp slipped.", "[Subtitle, 12 pt after] The beam held."]);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(1);
  expect(saved.text).toContain('the document has no paragraph style "Subtitle, bold"');
  expect(saved.text).toContain('parted by " · "');
  expect(saved.text).toMatch(/write instead: (?:\{\w+\} )?\[Subtitle · bold\] The warp slipped\./u);
  // Each line as the save says to write it is written.
  editBody(file, (ls) => ls.map((l) => l.replace("[Subtitle, ", "[Subtitle · ")));
  const again = await runAo(["save", file], {});
  expect(again.exit, again.text).toBe(0);
  expect(paraOf(file, "The warp slipped.")).toMatch(/<w:pStyle w:val="Subtitle"\/>[\s\S]*<w:b\/>/u);
});
