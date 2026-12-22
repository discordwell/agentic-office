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
