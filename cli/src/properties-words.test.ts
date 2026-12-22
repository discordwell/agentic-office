// The keywords, description and category of a Word file (File > Info in Word: Tags, Comments, Categories): styles.md's
// last line shows those the file has, so a name or a day they still hold can be written anew there, and a save writes
// one the line is given. A long description, or one of several lines, stays off the line.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { editCore, left, next, open, para, put } from "./testing/untrue.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A file whose text names Ulvar Brisk twice, with these elements in its core properties. */
const rules = (core: string): string =>
  editCore(
    wordFile(
      "Yard rules.docx",
      [para("Ask Ulvar Brisk for the key."), para("Ulvar Brisk signs the book each night.")].join(""),
      undefined,
      "Yard rules",
    ),
    (xml) => xml.replace("</cp:coreProperties>", `${core}</cp:coreProperties>`),
  );

const stylesAt = (file: string): string => join(`${file}.ao`, "styles.md");
const line = (file: string): string =>
  readFileSync(stylesAt(file), "utf8").split("\n").find((l) => l.startsWith("File properties: ")) ?? "";

function write(file: string, from: string, to: string): void {
  chmodSync(stylesAt(file), 0o644);
  const was = readFileSync(stylesAt(file), "utf8");
  expect(was).toContain(from);
  writeFileSync(stylesAt(file), was.replace(from, to));
}

const HELD =
  "<cp:keywords>keys, Ulvar Brisk</cp:keywords><dc:description>Changes go to Ulvar Brisk</dc:description><cp:category/>";

describe("the keywords, description and category of a Word file", () => {
  it("that a save left untrue are named by the line that shows them, and a save there writes them", async () => {
    const file = rules(HELD);
    const [said, ...more] = await left(file, put("Ulvar Brisk", "Ysolt Fenn"));
    expect(more).toEqual([]);
    expect(said).toMatch(
      /^"Ulvar Brisk", changed to "Ysolt Fenn" in 2 places, still stands in the file's keywords \(styles\.md line \d+\) \("keys, Ulvar Brisk"\) and the file's description \(styles\.md line \d+\) \("Changes go to Ulvar Brisk"\)\. Write "Ysolt Fenn" there, unless it means another name\.$/u,
    );
    write(file, 'keywords "keys, Ulvar Brisk"', 'keywords "keys, Ysolt Fenn"');
    write(file, 'description "Changes go to Ulvar Brisk"', 'description "Changes go to Ysolt Fenn"');
    expect(await next(file)).toEqual([]);
    const core = mainXml(file, "/docProps/core.xml");
    expect(core).toContain("<cp:keywords>keys, Ysolt Fenn</cp:keywords>");
    expect(core).toContain("<dc:description>Changes go to Ysolt Fenn</dc:description>");
    const closed = await runAo(["close", file], {});
    expect(closed.exit, closed.text).toBe(0);
  });

  it("stand on the line where the file has them, and an emptied one leaves it", async () => {
    const file = rules(HELD);
    await open(file);
    expect(line(file)).toContain('manager "" · keywords "keys, Ulvar Brisk" · description "Changes go to Ulvar Brisk" · language');
    expect(line(file)).not.toContain("category");
    write(file, 'keywords "keys, Ulvar Brisk"', 'keywords ""');
    expect(await next(file)).toEqual([]);
    expect(mainXml(file, "/docProps/core.xml")).toContain("<cp:keywords></cp:keywords>");
    expect(line(file)).toContain('manager "" · description "Changes go to Ulvar Brisk" · language');
  });

  it("are written where the line is given one the file has not", async () => {
    const file = rules("");
    await open(file);
    expect(line(file)).toContain('manager "" · language');
    write(file, 'manager "" · ', 'manager "" · category "Yard" · ');
    expect(await next(file)).toEqual([]);
    expect(mainXml(file, "/docProps/core.xml")).toContain("<cp:category>Yard</cp:category>");
    expect(line(file)).toContain('category "Yard"');
  });

  it("stay off the line where they are long or of several lines, and are named by their part", async () => {
    const file = rules(
      `<cp:keywords>${"yard, ".repeat(60)}Ulvar Brisk</cp:keywords><dc:description>Kept in the hut.\nChanges go to Ulvar Brisk</dc:description>`,
    );
    const said = await left(file, put("Ulvar Brisk", "Ysolt Fenn"));
    expect(line(file)).toContain('manager "" · language');
    expect(said).toHaveLength(1);
    expect(said[0]).toContain("the file's keywords (docProps/core.xml)");
    expect(said[0]).toContain("the file's description (docProps/core.xml)");
    expect(said[0]).toContain("change it in the saved file's XML, or say in your reply that it stays.");
  });
});
