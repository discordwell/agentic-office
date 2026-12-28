// A new line typed in header-footer.md with no [section N · header] stands among the lines of one header or footer: it
// is read as a line of that one, with [header] or [footer] alone too.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const HEAD = `<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr><w:r><w:t>Slip rules</w:t></w:r></w:p>`;

for (const track of [[], ["--track"]] as const)
  for (const typed of ["For members only", "[header] For members only", "[right-aligned] For members only", "[header · right-aligned] For members only"])
    it(`"${typed}" under a header's line is a line of that header${track.length === 0 ? "" : ", tracked"}`, async () => {
      const file = wordFile("Slip rules.docx", para("Boats are tied at both ends."), HEAD);
      expect((await runAo(["open", file], {})).exit).toBe(0);
      const path = `${file}.ao/header-footer.md`;
      const lines = readFileSync(path, "utf8").split("\n");
      const at = lines.findIndex((l) => l.includes("Slip rules"));
      writeFileSync(path, lines.toSpliced(at + 1, 0, typed).join("\n"));
      const r = await runAo(["save", file, ...track], {});
      expect(r.exit, r.text).toBe(0);
      const xml = mainXml(file, "/word/header1.xml");
      expect(xml).toMatch(/Slip rules[\s\S]*<w:p[ >][\s\S]*For members only/u);
      expect(xml.includes('<w:jc w:val="right"/>')).toBe(typed.includes("right-aligned"));
      expect(readFileSync(path, "utf8")).toMatch(/^\{\w{6}\} \[section 1 · header[^\]]*\] For members only$/mu);
    });

it.each([
  ["- Issue 2", "ListBullet"],
  ["1. Issue 2", "ListNumber"],
  ["[section 1 · header] - Issue 2", "ListBullet"],
])("an item typed under a header's line, as %s, is an item of a list", async (typed, style) => {
  const file = wordFile("Slip rules.docx", para("Boats are tied at both ends."), HEAD);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const path = `${file}.ao/header-footer.md`;
  const lines = readFileSync(path, "utf8").split("\n");
  writeFileSync(path, lines.toSpliced(lines.findIndex((l) => l.includes("Slip rules")) + 1, 0, typed).join("\n"));
  const r = await runAo(["save", file], {});
  expect(r.exit, r.text).toBe(0);
  expect(mainXml(file, "/word/header1.xml")).toMatch(new RegExp(`<w:pStyle w:val="${style}"/>.*Issue 2`, "su"));
});

/** The words of the file's header and of its footer, a field as its name, and where each stands. */
function shown(file: string): Record<string, string> {
  return Object.fromEntries(
    ["header1", "footer1", "header2", "footer2"].flatMap((name) => {
      const xml = mainXml(file, `/word/${name}.xml`);
      const said = [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<|<w:instrText[^>]*>\s*(\w+)/gu)].map((m) => m[1] ?? `<${m[2]}>`).join("");
      return xml === "" ? [] : [[name, `${/<w:jc w:val="(\w+)"/u.exec(xml)?.[1] ?? "left"}: ${said}`]];
    }),
  );
}

it.each([
  ["[header] Quay rules", "[footer · centered] Page ⟦field PAGE⟧"],
  ["header: Quay rules", "footer: [centered] Page ⟦field PAGE⟧"],
  ["## header", "Quay rules", "", "## footer", "[centered] Page ⟦field PAGE⟧"],
])("a file with no header takes its first ones typed by their kind alone, as %s", async (...typed) => {
  const file = wordFile("Slip rules.docx", para("Boats are tied at both ends."));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  writeFileSync(`${file}.ao/header-footer.md`, `${typed.join("\n")}\n`);
  const r = await runAo(["save", file], {});
  expect(r.exit, r.text).toBe(0);
  expect(shown(file)).toEqual({ header1: "left: Quay rules", footer1: "center: Page <PAGE>1" });
});

it.each([
  ["Quay rules", { header1: "left: Quay rules" }],
  ["Page ⟦field PAGE⟧", { footer1: "left: Page <PAGE>1" }],
])("words that name no kind in a file with no header get a line that can be saved, as %s", async (typed, now) => {
  const file = wordFile("Slip rules.docx", para("Boats are tied at both ends."));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  writeFileSync(`${file}.ao/header-footer.md`, `${typed}\n`);
  const refused = await runAo(["save", file], {});
  expect(refused.exit, refused.text).not.toBe(0);
  const instead = /write instead: (.+)/u.exec(refused.text)?.[1];
  writeFileSync(`${file}.ao/header-footer.md`, `${instead}\n`);
  const r = await runAo(["save", file], {});
  expect(r.exit, r.text).toBe(0);
  expect(shown(file)).toEqual(now);
});
