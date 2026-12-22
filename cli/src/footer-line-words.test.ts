// A header's or footer's line of header-footer.md starts with where it shows, [section 1 · footer], and takes the words
// of a look after that. Any other word there, a restart of the page numbers or a style's name, sets nothing in the file:
// the line is refused, a restart with the line of body.md that takes it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { newFile } from "./testing/new-file.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const feet = (file: string): string => join(`${file}.ao`, "header-footer.md");
const FOOT = "[section 1 · footer]";
/** A saved file of two lines whose footer says "Page 1". */
async function footed(): Promise<string> {
  const file = await newFile("Loom log.docx", ["The warp slipped.", "The beam held."]);
  writeFileSync(feet(file), `${FOOT} Page ⟦field PAGE: "1"⟧\n`);
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(readFileSync(feet(file), "utf8")).toContain(FOOT);
  return file;
}
const retag = (file: string, tag: string): void =>
  writeFileSync(feet(file), readFileSync(feet(file), "utf8").replace(/\[section 1[^\]]*\]/u, tag));

describe("a word after a footer line's placement", () => {
  it.each(["page numbers restart at 5", "page numbers from 5", "restart at 5"])(
    "[%s] is refused with the line that restarts the numbers, which then saves",
    async (word) => {
      const file = await footed();
      retag(file, `[section 1 · footer · ${word}]`);
      editBody(file, (ls) => ls.map((l) => l.replace("slipped", "slid")));
      const out = await runAo(["save", file], {});
      expect(out.exit, out.text).toBe(1);
      expect(out.text).toContain(
        "write page numbers from 5 in the [ ] of the line in body.md where section 1 ends",
      );
      expect(mainXml(file)).toContain("slid");

      retag(file, FOOT);
      editBody(file, (ls) =>
        ls.map((l) => l.replace(/^\[([^\]]*)\] ⟦end/u, "[$1 · page numbers from 5] ⟦end")),
      );
      const next = await runAo(["save", file], {});
      expect(next.exit, next.text).toBe(0);
      expect(mainXml(file)).toContain('w:start="5"');
    },
  );

  it("a style's name is refused as no word such a line takes, on the file's line and on a new one", async () => {
    const file = await footed();
    retag(file, "[section 1 · footer · Heading 1]");
    const text = readFileSync(feet(file), "utf8").trimEnd();
    writeFileSync(feet(file), `${text}\n[section 1 · footer · Title] Loom log\n`);
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(1);
    expect(out.text).toContain("header-footer.md line 1: [Heading 1] is no word a header's or footer's line takes");
    expect(out.text).toContain("header-footer.md line 2: [Title] is no word a header's or footer's line takes");
  });

  it("a look's words are taken", async () => {
    const file = await footed();
    retag(file, "[section 1 · footer · right-aligned]");
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(mainXml(file, "/word/footer1.xml")).toContain('<w:jc w:val="right"/>');
  });
});
